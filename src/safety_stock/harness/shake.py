"""3겹 · 흔들어 보기: 기준 통합문서 사본을 한 가지씩 망가뜨려 계산이 기대대로 반응하는지 본다.

시나리오 표는 설계 문서 7절 '3겹'의 1~21번 그대로다. 입력 통합문서는 바꾸지 않고 clone_wb 사본이나
tmp_dir에 저장한 사본만 바꾼다. 시나리오 하나에서 예상 밖 예외가 나면 그 시나리오만 막힘으로 적는다.

expect 형식: '입력오류' / '메모:X' / '경고:X'(2겹 check name) / '불변' / '산식통과'. '+'로 둘을 함께 요구한다.
"""
import contextlib
import io
import statistics
from dataclasses import dataclass, fields
from pathlib import Path
from typing import Callable

from openpyxl import Workbook

from safety_stock.common.xlsx import (
    InputError, find_header_row, find_sheet, header_map, norm_header, norm_sku, to_number,
)
from safety_stock.harness.formula import check_formulas
from safety_stock.harness.model import Check
from safety_stock.harness.pipeline import PipelineRun, Settings, clone_wb, run_pipeline, run_search_wb
from safety_stock.harness.sanity import check_inputs
from safety_stock.inventory_days.calc import BasisResult, CalcSettings, SkuResult
from safety_stock.purchase_master.loader import master_columns

LAYER = 3
# 백분위 순위를 바꾸는 시나리오에서 격리 검사로 비교하지 않는 BasisResult 필드(등급·Z에 따라 달라지는 값)
RANK_FIELDS = ('z', 'safety_stock', 'rop', 'target_days', 'ss_days', 'order', 'onhand_z',
               'stockout_prob', 'stockout_risk')
_MAX_SHOWN = 5  # 차이 목록을 실제값에 몇 개까지 적을지


@dataclass(frozen=True)
class Scenario:
    """흔들기 시나리오 하나. mutate(base_wb, actual_wb, target_sku)가 사본을 바꾼다.

    kind: 'pipeline'(사본으로 계산) · 'cli'(4번) · 'search'(20번) · 'twice'(19번).
    touches: mutate가 바꾸는 통합문서('base' · 'actual' · 'both'). 바꾸지 않는 쪽은 복제하지 않는다.
    blank: 메모 판정에서 함께 비어 있어야 하는 값('기준.필드' 또는 SkuResult 필드).
    """
    no: int
    name: str
    expect: str
    mutate: Callable[[Workbook, Workbook, str], None]
    rank_affecting: bool = False
    kind: str = 'pipeline'
    needs_target: bool = True
    touches: str = 'base'
    blank: tuple[str, ...] = ()


# ---------- 셀 찾기 ----------

def _first_row(ws, first: int, sku_col: int, sku: str) -> int:
    for r in range(first, ws.max_row + 1):
        if norm_sku(ws.cell(row=r, column=sku_col).value) == sku:
            return r
    raise LookupError(f"시트 '{ws.title}'에 SKU {sku} 행이 없음")


def _pm(base):
    """(구매마스터 시트, 제목 행, 열 번호들)."""
    ws = find_sheet(base, '구매마스터')
    hrow = find_header_row(ws, 'SKU')
    return ws, hrow, master_columns(ws, hrow)


def _pm_cell(base, sku: str, key: str):
    ws, hrow, cols = _pm(base)
    return ws.cell(row=_first_row(ws, hrow + 1, cols['sku'], sku), column=cols[key])


def _sales(wb):
    """(출고 시트, 제목 행, SKU 열, 주차 -> 열)."""
    ws = find_sheet(wb, 'WMS 출고', '출고실적')
    hrow = find_header_row(ws, 'SKU')
    weeks = {}
    for c in ws[hrow]:
        h = norm_header(c.value)
        if h.startswith('WK') and h[2:].isdigit():
            weeks.setdefault(int(h[2:]), c.column)
    return ws, hrow, header_map(ws, hrow)['SKU'], weeks


def _correction_cell(base, sku: str):
    ws = find_sheet(base, 'Summary_가중평균')
    hrow = find_header_row(ws, 'SKU')
    hmap = header_map(ws, hrow)
    return ws.cell(row=_first_row(ws, hrow + 1, hmap['SKU'], sku), column=hmap['과소예측보정계수'])


def _actual_weeks(settings: Settings, weeks: dict[int, int]) -> list[int]:
    c = settings.calc
    return [col for w, col in sorted(weeks.items()) if c.actual_first_week <= w <= c.actual_last_week]


class Unverifiable(Exception):
    """흔들기가 실제로 아무 값도 바꾸지 못해 검사할 수 없음(→ 검사불가)."""


def _scale(ws, rows, cols, factor: float) -> int:
    """숫자 칸에 factor를 곱하고, 값이 실제로 바뀐 칸 수를 돌려준다(0은 곱해도 그대로라 세지 않는다)."""
    changed = 0
    for r in rows:
        for c in cols:
            n = to_number(ws.cell(row=r, column=c).value)
            if n is not None:
                ws.cell(row=r, column=c).value = n * factor
                changed += n * factor != n
    return changed


# ---------- 시나리오별 바꾸기 (settings가 필요한 것은 run_shake가 묶어 준다) ----------

def _drop_master(base, actual, sku):
    del base[find_sheet(base, '구매마스터').title]


def _drop_lt_header(base, actual, sku):
    ws, hrow, _ = _pm(base)
    col = header_map(ws, hrow)[norm_header('리드타임(일)')]
    ws.cell(row=hrow, column=col).value = None


def _drop_last_validation_week(settings):
    def mutate(base, actual, sku):
        ws, _, _, weeks = _sales(actual)
        ws.delete_cols(weeks[settings.validation_weeks[-1]])
    return mutate


def _set_pm(key: str, value):
    def mutate(base, actual, sku):
        _pm_cell(base, sku, key).value = value
    return mutate


def _weight_sum_12(base, actual, sku):
    wf = to_number(_pm_cell(base, sku, 'weight_fcst').value) or 0.0
    _pm_cell(base, sku, 'weight_actual').value = round(1.2 - wf, 10)


def _set_correction(value):
    def mutate(base, actual, sku):
        _correction_cell(base, sku).value = value
    return mutate


def _blank_actual(settings):
    def mutate(base, actual, sku):
        ws, hrow, sku_col, weeks = _sales(base)
        r = _first_row(ws, hrow + 1, sku_col, sku)
        for c in _actual_weeks(settings, weeks):
            ws.cell(row=r, column=c).value = None
    return mutate


def _drop_fcst_rows(base, actual, sku):
    ws = find_sheet(base, 'SCM FCST')
    hrow = find_header_row(ws, '품목 ID')
    col = header_map(ws, hrow)['품목ID']
    for r in range(ws.max_row, hrow, -1):  # 아래부터 지워야 행 번호가 밀리지 않는다
        if norm_sku(ws.cell(row=r, column=col).value) == sku:
            ws.delete_rows(r)


def _duplicate_master_row(base, actual, sku):
    ws, hrow, cols = _pm(base)
    r = _first_row(ws, hrow + 1, cols['sku'], sku)
    values = [c.value for c in ws[r]]
    new = ws.max_row + 1
    for i, v in enumerate(values, start=1):
        ws.cell(row=new, column=i).value = v
    # 값을 다르게: 가중치를 바꾸고 리드타임을 늘린다(첫 행이 쓰이므로 결과는 같아야 한다)
    ws.cell(row=new, column=cols['weight_actual']).value = 0.1
    ws.cell(row=new, column=cols['weight_fcst']).value = 0.9
    lt = to_number(ws.cell(row=r, column=cols['lead_time_days']).value) or 0.0
    ws.cell(row=new, column=cols['lead_time_days']).value = lt + 30


def _spike(settings):
    def mutate(base, actual, sku):
        ws, hrow, sku_col, weeks = _sales(base)
        r = _first_row(ws, hrow + 1, sku_col, sku)
        cols = _actual_weeks(settings, weeks)
        vals = [n for c in cols if (n := to_number(ws.cell(row=r, column=c).value)) is not None]
        usual = statistics.fmean(vals) if vals else 0.0
        ws.cell(row=r, column=cols[-1]).value = usual * 100 if usual else 100.0
    return mutate


def _mangle_sku(base, actual, sku):
    """모든 시트의 SKU·품목 ID 열에서 대상 SKU를 앞뒤 공백 + 소문자로 바꾼다."""
    for wb in (base, actual):
        for ws in wb.worksheets:
            for title in ('SKU', '품목 ID'):
                try:
                    hrow = find_header_row(ws, title)
                except InputError:
                    continue
                col = header_map(ws, hrow)[norm_header(title)]
                for r in range(hrow + 1, ws.max_row + 1):
                    cell = ws.cell(row=r, column=col)
                    if norm_sku(cell.value) == sku:
                        cell.value = f'  {str(cell.value).strip().lower()} '


def _shuffle_master(base, actual, sku):
    """구매마스터 데이터 행을 SKU 묶음 단위로 거꾸로 놓는다(같은 SKU 행끼리의 순서는 유지해 첫 행이 그대로)."""
    ws, hrow, cols = _pm(base)
    groups: dict[str | None, list[list]] = {}
    width = ws.max_column
    for r in range(hrow + 1, ws.max_row + 1):
        sku_r = norm_sku(ws.cell(row=r, column=cols['sku']).value)
        groups.setdefault(sku_r, []).append([ws.cell(row=r, column=c).value for c in range(1, width + 1)])
    blank = groups.pop(None, [])
    rows = [row for g in reversed(list(groups.values())) for row in g] + blank
    for r, values in enumerate(rows, start=hrow + 1):
        for c, v in enumerate(values, start=1):
            ws.cell(row=r, column=c).value = v


def _double_holdout(settings):
    def mutate(base, actual, sku):
        ws, hrow, _, weeks = _sales(actual)
        cols = [weeks[w] for w in settings.holdout_weeks if w in weeks]
        if not _scale(ws, range(hrow + 1, ws.max_row + 1), cols, 2):
            raise Unverifiable(f'holdout 주차({settings.holdout_weeks.start}~{settings.holdout_weeks[-1]})에 '
                               f'바꿀 출고 값이 없음(있는 주차 열 {len(cols)}개)')
    return mutate


def _double_future(settings):
    def mutate(base, actual, sku):
        ws, hrow, sku_col, weeks = _sales(base)
        last = settings.calc.actual_last_week
        future = [col for w, col in weeks.items() if w > last]
        if _scale(ws, range(hrow + 1, ws.max_row + 1), future, 2):
            return
        # 뒤 주차 열이 없거나 모두 비어(0) 바뀐 값이 없으면 WK{last+1} 열(없으면 새로 만듦)에 큰 값을 넣는다
        col = weeks.get(last + 1)
        if col is None:
            col = ws.max_column + 1
            ws.cell(row=hrow, column=col).value = f'WK{last + 1:02d}'
        for r in range(hrow + 1, ws.max_row + 1):
            if norm_sku(ws.cell(row=r, column=sku_col).value) is not None:
                ws.cell(row=r, column=col).value = 1e6
    return mutate


def _nothing(base, actual, sku):
    pass


def build_scenarios(settings: Settings) -> list[Scenario]:
    """설계 문서 7절 표의 1~21번. 주차를 쓰는 시나리오는 settings에 맞춰 만든다."""
    return [
        Scenario(1, '구매마스터 시트 삭제', '입력오류', _drop_master, needs_target=False),
        Scenario(2, '필수 열(리드타임(일)) 제목 삭제', '입력오류', _drop_lt_header, needs_target=False),
        Scenario(3, '실제 출고 마지막 검증 주차 열 삭제', '입력오류', _drop_last_validation_week(settings),
                 needs_target=False, touches='actual'),
        Scenario(4, '--actual-last-week ≥ 검증 시작 주차', '입력오류', _nothing, kind='cli',
                 needs_target=False),
        Scenario(5, '실적 가중치 빈 칸', '메모:가중치없음', _set_pm('weight_actual', None),
                 blank=('가중평균.rop',)),
        Scenario(6, '가중치 합 1.2', '메모:가중치합오류', _weight_sum_12),
        Scenario(7, '리드타임 0', '메모:리드타임없음', _set_pm('lead_time_days', 0), rank_affecting=True,
                 blank=('가중평균.rop',)),
        Scenario(8, '리드타임 음수', '메모:리드타임없음+경고:음수 값', _set_pm('lead_time_days', -7),
                 rank_affecting=True, blank=('가중평균.rop',)),
        Scenario(9, '보정계수 0', '메모:보정계수이상', _set_correction(0)),
        Scenario(10, '보정계수 50', '메모:보정계수이상', _set_correction(50)),
        Scenario(11, '보정계수 빈 칸', '메모:보정계수없음', _set_correction(None),
                 blank=('실적기준.target_days', 'FCST기준.target_days')),
        Scenario(12, '출고 실적 주차 모두 빈 칸', '메모:실적없음', _blank_actual(settings),
                 blank=('actual_mean',)),
        Scenario(13, 'FCST 시트에서 삭제', '메모:FCST없음', _drop_fcst_rows, blank=('fcst_mean',)),
        Scenario(14, "숫자 칸에 글자 'abc'", '경고:글자 칸', _set_pm('weight_actual', 'abc')),
        Scenario(15, '구매마스터 행 다른 값으로 중복', '경고:중복 SKU', _duplicate_master_row),
        Scenario(16, '실적 주차 하나 100배 출고', '산식통과', _spike(settings)),
        Scenario(17, 'SKU 앞뒤 공백·소문자', '불변', _mangle_sku, touches='both'),
        Scenario(18, '구매마스터 행 순서 뒤섞기', '불변', _shuffle_master, needs_target=False),
        Scenario(19, '같은 입력으로 두 번 실행', '불변', _nothing, kind='twice', needs_target=False),
        Scenario(20, '실제 출고 holdout 구간 2배', '불변', _double_holdout(settings), kind='search',
                 needs_target=False, touches='actual'),
        Scenario(21, '기준 출고 실적 마지막 주차 뒤 값 2배', '불변', _double_future(settings),
                 needs_target=False),
    ]


# 번호·이름·기대 반응 확인용(기본 설정 기준). run_shake는 넘겨받은 settings로 다시 만든다.
SCENARIOS: list[Scenario] = build_scenarios(Settings(
    calc=CalcSettings(),
    validation_weeks=range(35, 44), select_weeks=range(35, 39), holdout_weeks=range(39, 44)))


# ---------- 판정 ----------

def pick_target(run: PipelineRun) -> str | None:
    """results 순서대로 메모가 없고 구매마스터·출고·FCST에 모두 있는 첫 SKU."""
    b = run.base
    for res in run.results:
        sku = res.inputs.sku
        if not res.memo and sku in b.pm and sku in b.sales.by_sku and sku in b.fcst.by_sku:
            return sku
    return None


@dataclass
class _Context:
    base_wb: Workbook
    actual_wb: Workbook
    settings: Settings
    original: PipelineRun
    tmp_dir: Path
    target: str | None
    _warnings: list[Check] | None = None

    def original_warnings(self) -> list[Check]:
        """원본 통합문서의 2겹 경고(한 번만 계산해 둔다)."""
        if self._warnings is None:
            self._warnings = [c for c in check_inputs(self.base_wb, self.actual_wb, self.settings)
                              if c.status == '경고']
        return self._warnings


def _warn_key(c: Check) -> tuple:
    return c.name, c.target, c.actual


def _flat(res: SkuResult, *, isolation: bool, rank_affecting: bool) -> dict:
    """비교할 값을 '기준.필드' 키로 편다. 격리는 BasisResult(+등급)만, 불변은 inputs 밖 전 필드."""
    skip = RANK_FIELDS if rank_affecting else ()
    out = {f'{basis}.{f.name}': getattr(br, f.name)
           for basis, br in res.bases.items() for f in fields(BasisResult) if f.name not in skip}
    if isolation:
        if not rank_affecting:
            out['grade'] = res.inputs.grade
    else:
        out.update(actual_mean=res.actual_mean, fcst_mean=res.fcst_mean, memo=tuple(res.memo))
    return out


def _diffs(orig: list[SkuResult], new: list[SkuResult], *, exclude: str | None = None,
           isolation: bool = False, rank_affecting: bool = False) -> list[str]:
    """SKU 키로 맞춰 다른 값 목록('SKU:필드'). exclude SKU는 건너뛴다(순서 무시)."""
    a = {r.inputs.sku: r for r in orig}
    b = {r.inputs.sku: r for r in new}
    out = []
    for sku in [*a, *(s for s in b if s not in a)]:
        if sku == exclude:
            continue
        if sku not in a or sku not in b:
            out.append(f'{sku}:{"사라짐" if sku in a else "새로 생김"}')
            continue
        fa = _flat(a[sku], isolation=isolation, rank_affecting=rank_affecting)
        fb = _flat(b[sku], isolation=isolation, rank_affecting=rank_affecting)
        out += [f'{sku}:{k}' for k in fa if fa[k] != fb.get(k)]
    return out


def _show(diffs: list[str]) -> str:
    more = f' 외 {len(diffs) - _MAX_SHOWN}건' if len(diffs) > _MAX_SHOWN else ''
    return ', '.join(diffs[:_MAX_SHOWN]) + more


def _value(res: SkuResult, path: str):
    if '.' in path:
        basis, name = path.split('.')
        return getattr(res.bases[basis], name)
    return getattr(res, path)


def _judge_part(part: str, sc: Scenario, ctx: _Context, run: PipelineRun | None,
                err: InputError | None, books) -> tuple[bool, str]:
    """기대 반응 한 조각을 판정해 (통과 여부, 실제 반응 설명)."""
    if part == '입력오류':
        return (True, f'InputError: {err}') if err else (False, '오류 없이 계산됨')
    if part.startswith('경고:'):
        # 원본에 이미 있던 같은 이름 경고로 통과하지 않도록, 사본에서 새로 생긴 경고(이름·대상·값 기준)만 센다
        name = part[3:]
        before = {_warn_key(c) for c in ctx.original_warnings() if c.name == name}
        hits = [c for c in check_inputs(*books, ctx.settings)
                if c.name == name and c.status == '경고' and _warn_key(c) not in before]
        return bool(hits), (f"2겹 '{name}' 새 경고 {len(hits)}건" + (f'({hits[0].target})' if hits else '')
                            + (f', 원본에 있던 같은 경고 {len(before)}건 제외' if before else ''))
    if err:
        return False, f'InputError: {err}'
    if part.startswith('메모:'):
        memo = part[3:]
        res = next((r for r in run.results if r.inputs.sku == ctx.target), None)
        if res is None:
            return False, f'대상 SKU {ctx.target} 결과 없음'
        filled = [p for p in sc.blank if _value(res, p) is not None]
        ok = memo in res.memo and not filled
        text = f"메모 {', '.join(res.memo) or '없음'}"
        return ok, text + (f'; 비어야 할 값이 있음: {", ".join(filled)}' if filled else '')
    if part == '불변':
        d = _diffs(ctx.original.results, run.results)
        return not d, '원본과 같음' if not d else f'다름: {_show(d)}'
    if part == '산식통과':
        blocked = [c for c in check_formulas(run, ctx.settings) if c.status == '막힘']
        before = next(r for r in ctx.original.results if r.inputs.sku == ctx.target)
        after = next(r for r in run.results if r.inputs.sku == ctx.target)
        # 실적 가중치가 0이면 가중평균 수요는 안 바뀌므로, 흔든 입력이 반영됐는지는 실적 평균으로 판단한다
        d0, d1 = before.actual_mean, after.actual_mean
        changed = d0 != d1
        return (not blocked and changed,
                f'1겹 막힘 {len(blocked)}건, 실적 평균 {d0} → {d1}' + ('' if changed else '(안 바뀜)'))
    return False, f"알 수 없는 기대 반응 '{part}'"


def _check(sc: Scenario, target: str, status: str, actual: str | None = None, note: str | None = None) -> Check:
    return Check(LAYER, f'#{sc.no} {sc.name}', target, status, expected=sc.expect, actual=actual, note=note)


def _run_pipeline_kind(sc: Scenario, ctx: _Context, target: str) -> list[Check]:
    base = clone_wb(ctx.base_wb) if sc.touches in ('base', 'both') else ctx.base_wb
    actual = clone_wb(ctx.actual_wb) if sc.touches in ('actual', 'both') else ctx.actual_wb
    sc.mutate(base, actual, ctx.target)
    run, err = None, None
    try:
        run = run_pipeline(base, actual, ctx.settings)
    except InputError as e:
        err = e
    judged = [_judge_part(p, sc, ctx, run, err, (base, actual)) for p in sc.expect.split('+')]
    ok = all(j[0] for j in judged)
    checks = [_check(sc, target, '통과' if ok else '막힘', actual=' / '.join(j[1] for j in judged))]

    if run is None:
        iso = Check(LAYER, f'#{sc.no} 격리', target, '통과', note='계산이 멈춰 비교할 결과 없음(해당 없음)')
    else:
        d = _diffs(ctx.original.results, run.results, exclude=ctx.target if sc.needs_target else None,
                   isolation=True, rank_affecting=sc.rank_affecting)
        note = '순위 영향 시나리오: 등급·Z 관련 값 제외' if sc.rank_affecting else None
        iso = Check(LAYER, f'#{sc.no} 격리', target, '막힘' if d else '통과',
                    expected='대상 밖 SKU 결과가 원본과 같음', actual=_show(d) if d else '같음', note=note)
    return checks + [iso]


def _run_cli(sc: Scenario, ctx: _Context, target: str) -> list[Check]:
    from safety_stock.__main__ import main

    folder = Path(ctx.tmp_dir) / f'shake_{sc.no}'
    folder.mkdir(parents=True, exist_ok=True)
    base, actual = folder / 'base.xlsx', folder / 'actual.xlsx'
    ctx.base_wb.save(base)
    ctx.actual_wb.save(actual)
    v = ctx.settings.validation_weeks
    out = io.StringIO()
    # 명령줄 메시지는 하네스 콘솔 대신 note에 남긴다. argparse 오류 등 SystemExit도 이 시나리오 안에서 받는다
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
        try:
            rc = main([str(base), '--actual', str(actual), '-o', str(folder / 'out.xlsx'),
                       '--actual-last-week', str(v.start), '--validation-weeks', f'{v.start}-{v[-1]}'])
        except SystemExit as e:
            rc = e.code if isinstance(e.code, int) else 1
    text = out.getvalue().strip()
    mentioned = '--actual-last-week' in text  # 엉뚱한 이유의 종료 코드 2를 통과로 치지 않는다
    return [_check(sc, target, '통과' if rc == 2 and mentioned else '막힘',
                   actual=f'종료 코드 {rc}' + ('' if mentioned else ", 메시지에 '--actual-last-week' 없음"),
                   note=text or None)]


def _run_twice(sc: Scenario, ctx: _Context, target: str) -> list[Check]:
    first = run_pipeline(ctx.base_wb, ctx.actual_wb, ctx.settings)
    second = run_pipeline(ctx.base_wb, ctx.actual_wb, ctx.settings)
    d = _diffs(first.results, second.results) + _diffs(ctx.original.results, first.results)
    return [_check(sc, target, '막힘' if d else '통과', actual=f'다름: {_show(d)}' if d else '두 번 모두 원본과 같음')]


def _run_search(sc: Scenario, ctx: _Context, target: str) -> list[Check]:
    tmp = Path(ctx.tmp_dir)
    folders = [tmp / f'shake_{sc.no}_원본', tmp / f'shake_{sc.no}_흔듦']
    for f in folders:
        f.mkdir(parents=True, exist_ok=True)
    actual = clone_wb(ctx.actual_wb)
    sc.mutate(ctx.base_wb, actual, ctx.target)  # 바꿀 값이 없으면 탐색 전에 검사불가로 끝낸다
    before = run_search_wb(ctx.base_wb, ctx.actual_wb, ctx.settings, folders[0])
    after = run_search_wb(ctx.base_wb, actual, ctx.settings, folders[1])
    pick = lambda s: [(c.group, c.chosen) for c in s.choices]  # noqa: E731
    if not before.choices:  # 비교할 선택이 없으면 '같음'이 빈 통과가 된다
        raise Unverifiable('원본 가중치 탐색에 선택 결과가 없어 비교할 수 없음')
    same_choice = pick(before) == pick(after)
    d = _diffs(ctx.original.results, run_pipeline(ctx.base_wb, actual, ctx.settings).results)
    parts = ['선택 가중치 같음' if same_choice else f'선택 가중치 다름: {pick(before)} → {pick(after)}',
             '산출결과 같음' if not d else f'산출결과 다름: {_show(d)}']
    return [_check(sc, target, '통과' if same_choice and not d else '막힘', actual=' / '.join(parts))]


_RUNNERS = {'pipeline': _run_pipeline_kind, 'cli': _run_cli, 'twice': _run_twice, 'search': _run_search}


def _run_scenario(sc: Scenario, ctx: _Context) -> list[Check]:
    """시나리오 하나를 돌려 결과 줄(+격리 줄)을 돌려준다. 예상 밖 예외는 그 시나리오만 막힘."""
    target = ctx.target if sc.needs_target else '전체'
    if sc.needs_target and ctx.target is None:
        return [_check(sc, '-', '검사불가', note='메모 없는 대상 SKU가 없음')]
    try:
        return _RUNNERS[sc.kind](sc, ctx, target)
    except Unverifiable as e:
        return [_check(sc, target, '검사불가', note=str(e))]
    except Exception as e:  # noqa: BLE001 - 시나리오 하나의 사고가 나머지를 막지 않게
        return [_check(sc, target, '막힘', actual='예상 밖 예외', note=f'{type(e).__name__}: {e}')]


def run_shake(base_wb, actual_wb, settings: Settings, original: PipelineRun, tmp_dir: Path,
              only: set[int] | None = None) -> list[Check]:
    """3겹 검사 줄 목록. only를 주면 그 번호의 시나리오만 돈다. 입력 통합문서는 바꾸지 않는다."""
    ctx = _Context(base_wb, actual_wb, settings, original, Path(tmp_dir), pick_target(original))
    checks: list[Check] = []
    for sc in build_scenarios(settings):
        if only is None or sc.no in only:
            checks += _run_scenario(sc, ctx)
    return checks
