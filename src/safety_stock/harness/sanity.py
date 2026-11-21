"""2겹: 입력 파일 점검(중복·글자·오류값·음수·검증 주차)과 결과 상식 범위 검사."""
import re

from safety_stock.common.xlsx import (
    InputError, find_header_row, find_sheet, header_map, norm_header, norm_sku, to_number,
)
from safety_stock.harness import limits
from safety_stock.harness.model import Check
from safety_stock.harness.pipeline import PipelineRun, Settings
from safety_stock.inventory_days.validate import NOT_CALCULATED
from safety_stock.purchase_master.loader import master_columns

_WK_RE = re.compile(r'^WK(\d+)$')
_FCST_WEEK_RE = re.compile(r'^W\d{1,2}\(\d{2}/\d{2}\)$')
_PM_NUMERIC = ['weight_actual', 'weight_fcst', 'lead_time_days', 'current_ss', 'price',
               'begin_stock', 'end_stock', 'fcst_qty']
_LAYER = 2


def _addr(ws, row: int, col: int) -> str:
    return f'{ws.title}!{ws.cell(row=row, column=col).coordinate}'


class _Sheet:
    """점검 대상 시트 하나: SKU 열, 숫자 열, 음수 금지 열, 데이터 시작 행."""

    def __init__(self, ws, sku_col: int, first_row: int, numeric: list[int], non_negative: list[int],
                 check_dup: bool = True):
        self.ws, self.sku_col, self.first_row = ws, sku_col, first_row
        self.numeric, self.non_negative, self.check_dup = numeric, non_negative, check_dup


def _plain_sheets(base_wb, actual_wb) -> list[_Sheet]:
    """읽을 수 있는 시트만 모은다. 시트·열이 없으면 건너뛴다(본 계산이 InputError로 알린다)."""
    sheets: list[_Sheet] = []

    def attempt(fn):
        try:
            s = fn()
        except (InputError, KeyError):
            return
        if s:
            sheets.append(s)

    def master():
        ws = find_sheet(base_wb, '구매마스터')
        hrow = find_header_row(ws, 'SKU')
        cols = master_columns(ws, hrow)
        if cols['sku'] is None:
            return None
        num = [cols[k] for k in _PM_NUMERIC if cols[k]]
        neg = [cols['lead_time_days']] if cols['lead_time_days'] else []
        return _Sheet(ws, cols['sku'], hrow + 1, num, neg)

    def wk_sheet(wb):
        ws = find_sheet(wb, 'WMS 출고', '출고실적')
        hrow = find_header_row(ws, 'SKU')
        hmap = header_map(ws, hrow)
        wk = [c.column for c in ws[hrow] if _WK_RE.match(norm_header(c.value))]
        return _Sheet(ws, hmap['SKU'], hrow + 1, wk, wk)

    def fcst():
        ws = find_sheet(base_wb, 'SCM FCST')
        hrow = find_header_row(ws, '품목 ID')
        sku_col = header_map(ws, hrow)['품목ID']
        cols, label_row = [], hrow
        for r in (hrow, hrow + 1):
            for c in ws[r]:
                if isinstance(c.value, str) and _FCST_WEEK_RE.match(c.value.strip()):
                    cols.append(c.column)
                    label_row = r
        return _Sheet(ws, sku_col, label_row + 1, sorted(set(cols)), [])

    def onhand():
        ws = next((base_wb[n] for n in base_wb.sheetnames if '현재고' in n and 'Summary' not in n), None)
        if ws is None:
            return None
        hrow = find_header_row(ws, '품목 ID')
        hmap = header_map(ws, hrow)
        col = hmap.get('현재고')
        return _Sheet(ws, hmap['품목ID'], hrow + 1, [col] if col else [], [col] if col else [],
                      check_dup=False)

    def summary():
        ws = find_sheet(base_wb, 'Summary_가중평균')
        hrow = find_header_row(ws, 'SKU')
        hmap = header_map(ws, hrow)
        col = hmap.get('과소예측보정계수')
        return _Sheet(ws, hmap['SKU'], hrow + 1, [col] if col else [], [])

    attempt(master)
    attempt(lambda: wk_sheet(base_wb))
    attempt(fcst)
    attempt(onhand)
    attempt(summary)
    attempt(lambda: wk_sheet(actual_wb))
    return sheets


def check_inputs(base_wb, actual_wb, settings: Settings) -> list[Check]:
    """입력 통합문서 두 개를 훑어 중복·글자·오류값·음수·검증 주차·가중치·보정계수를 점검한다."""
    dups: list[Check] = []
    texts: list[Check] = []
    errors: list[Check] = []
    negatives: list[Check] = []
    for sh in _plain_sheets(base_wb, actual_wb):
        ws = sh.ws
        seen: dict[str, int] = {}
        for r in range(sh.first_row, ws.max_row + 1):
            sku = norm_sku(ws.cell(row=r, column=sh.sku_col).value)
            if sku is None:
                continue
            if sh.check_dup:
                if sku in seen:
                    dups.append(Check(_LAYER, '중복 SKU', f'{ws.title}!{sku}', '경고',
                                      actual=f'{r}행', note=f'첫 행({seen[sku]}행) 사용'))
                else:
                    seen[sku] = r
            for c in sh.numeric:
                v = ws.cell(row=r, column=c).value
                if v is None or (isinstance(v, str) and not v.strip()):
                    continue
                n = to_number(v)
                if n is None:
                    if isinstance(v, str) and v.strip().startswith('#'):
                        errors.append(Check(_LAYER, '오류값 칸', _addr(ws, r, c), '경고', actual=str(v)))
                    else:
                        texts.append(Check(_LAYER, '글자 칸', _addr(ws, r, c), '경고', actual=str(v)))
                elif n < 0 and c in sh.non_negative:
                    negatives.append(Check(_LAYER, '음수 값', _addr(ws, r, c), '경고', actual=str(v)))

    checks: list[Check] = []
    for name, found, ok in (('중복 SKU', dups, '중복 SKU 없음'), ('글자 칸', texts, '숫자 열에 글자 없음'),
                            ('오류값 칸', errors, '엑셀 오류값 없음'), ('음수 값', negatives, '음수 없음')):
        checks += found or [Check(_LAYER, name, '입력 전체', '통과', note=ok)]
    checks += _check_validation_weeks(actual_wb, settings)
    checks += _check_weights(base_wb)
    checks += _check_correction(base_wb)
    return checks


def _check_validation_weeks(actual_wb, settings: Settings) -> list[Check]:
    try:
        ws = find_sheet(actual_wb, 'WMS 출고', '출고실적')
        hrow = find_header_row(ws, 'SKU')
    except InputError:
        return []
    have = {int(m.group(1)) for c in ws[hrow] if (m := _WK_RE.match(norm_header(c.value)))}
    need = set(settings.validation_weeks) | set(settings.holdout_weeks)
    missing = sorted(need - have)
    if missing:
        return [Check(_LAYER, '검증 주차 없음', ws.title, '막힘',
                      expected=f'WK{min(need):02d}~WK{max(need):02d}',
                      actual=', '.join(f'WK{n:02d}' for n in missing))]
    return [Check(_LAYER, '검증 주차 없음', ws.title, '통과', note='검증 주차가 모두 있음')]


def _check_weights(base_wb) -> list[Check]:
    """구매마스터 실적 가중치 + FCST 가중치가 1이 아닌 SKU를 경고한다."""
    try:
        ws = find_sheet(base_wb, '구매마스터')
        hrow = find_header_row(ws, 'SKU')
        cols = master_columns(ws, hrow)
    except InputError:
        return []
    if not (cols['sku'] and cols['weight_actual'] and cols['weight_fcst']):
        return []
    bad, seen = [], set()
    for r in range(hrow + 1, ws.max_row + 1):
        sku = norm_sku(ws.cell(row=r, column=cols['sku']).value)
        if sku is None or sku in seen:
            continue
        seen.add(sku)
        a = to_number(ws.cell(row=r, column=cols['weight_actual']).value)
        f = to_number(ws.cell(row=r, column=cols['weight_fcst']).value)
        if a is not None and f is not None and abs(a + f - 1) > 1e-6:
            bad.append(Check(_LAYER, '가중치 합', f'{ws.title}!{sku}', '경고', expected='1',
                             actual=f'{a + f:g}'))
    return bad or [Check(_LAYER, '가중치 합', ws.title, '통과', note='가중치 합이 모두 1')]


def _check_correction(base_wb) -> list[Check]:
    """Summary_가중평균의 과소예측보정계수가 0 이하이거나 3 초과인 칸을 경고한다."""
    try:
        ws = find_sheet(base_wb, 'Summary_가중평균')
        hrow = find_header_row(ws, 'SKU')
        hmap = header_map(ws, hrow)
    except InputError:
        return []
    col = hmap.get('과소예측보정계수')
    if col is None:
        return []
    bad = []
    for r in range(hrow + 1, ws.max_row + 1):
        v = to_number(ws.cell(row=r, column=col).value)
        if v is not None and (v <= 0 or v > 3):
            bad.append(Check(_LAYER, '보정계수 범위', _addr(ws, r, col), '경고', expected='0 초과 3 이하',
                             actual=f'{v:g}'))
    return bad or [Check(_LAYER, '보정계수 범위', ws.title, '통과', note='보정계수가 범위 안')]


def check_results(run: PipelineRun) -> list[Check]:
    """계산 결과와 검증 지표가 상식 범위 안인지 본다. 위반이 없으면 항목마다 통과 한 줄."""
    neg, over, prob = [], [], []
    for res in run.results:
        for basis, b in res.bases.items():
            t = f'{res.inputs.sku}/{basis}'
            if b.target_days is not None:
                if b.target_days < 0:
                    neg.append(Check(_LAYER, '적정재고일수 음수', t, '막힘', expected='0 이상',
                                     actual=f'{b.target_days:g}'))
                elif b.target_days > limits.MAX_TARGET_DAYS:
                    over.append(Check(_LAYER, '적정재고일수 과대', t, '경고',
                                      expected=f'{limits.MAX_TARGET_DAYS} 이하', actual=f'{b.target_days:g}'))
            if b.stockout_prob is not None and not 0 <= b.stockout_prob <= 1:
                prob.append(Check(_LAYER, '결품확률 범위', t, '막힘', expected='0~1',
                                  actual=f'{b.stockout_prob:g}'))
    wneg, wover, cov = [], [], []
    for m in run.metrics:
        t = f'{m.scope}/{m.basis}'
        if m.wape is not None:
            if m.wape < 0:
                wneg.append(Check(_LAYER, 'WAPE 음수', t, '막힘', expected='0 이상', actual=f'{m.wape:g}'))
            elif m.wape > limits.MAX_WAPE and m.scope in ('전체', '공통'):
                wover.append(Check(_LAYER, 'WAPE 과대', t, '경고', expected=f'{limits.MAX_WAPE:g} 이하',
                                   actual=f'{m.wape:g}'))
        if m.scope == '전체' and m.coverage is not None and m.coverage < limits.MIN_COVERAGE:
            cov.append(Check(_LAYER, '결품방어율 낮음', t, '경고', expected=f'{limits.MIN_COVERAGE:g} 이상',
                             actual=f'{m.coverage:g}'))

    checks: list[Check] = []
    for name, found, ok in (('적정재고일수 음수', neg, '음수 없음'),
                            ('적정재고일수 과대', over, f'{limits.MAX_TARGET_DAYS}일 이하'),
                            ('결품확률 범위', prob, '모두 0~1'), ('WAPE 음수', wneg, '음수 없음'),
                            ('WAPE 과대', wover, f'{limits.MAX_WAPE:g} 이하'),
                            ('결품방어율 낮음', cov, f'{limits.MIN_COVERAGE:g} 이상')):
        checks += found or [Check(_LAYER, name, '결과 전체', '통과', note=ok)]

    scored = [r for r in run.validation if r.memo != NOT_CALCULATED]
    if not scored:
        checks.append(Check(_LAYER, '채점 제외 비율', '가중평균', '검사불가', note='채점 대상 행이 없음'))
    else:
        n_ex = sum(1 for r in scored if r.checks['가중평균'].excluded)
        ratio = n_ex / len(scored)
        checks.append(Check(_LAYER, '채점 제외 비율', '가중평균',
                            '경고' if ratio > limits.MAX_EXCLUDED_RATIO else '통과',
                            expected=f'{limits.MAX_EXCLUDED_RATIO:g} 이하', actual=f'{ratio:g}'))
    return checks
