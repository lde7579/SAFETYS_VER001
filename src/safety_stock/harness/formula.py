"""1겹 · 산식 지키기: 산식 문서(docs/safety-stock-formulas.md)만 보고 따로 다시 계산해 계산 결과와 맞춘다.

calc.py·grade.py·validate.py를 import하지 않는다(같은 코드로 같은 답을 확인하는 것은 검사가 아니다).
입력은 로더가 읽은 run.base의 pm·sales·fcst·onhand·corrections만 쓴다. run.base.grades(코드가 계산한
등급)는 입력으로 쓰지 않고 '재고등급' 검사의 비교 대상으로만 쓴다.
문서가 정하지 않은 규칙(빈 칸, 리드타임 0 이하, 보정계수 없음 등)은 README·이전 설계 문서의 규칙을 따른다.
"""
import math
import statistics
from dataclasses import dataclass

from safety_stock.harness.model import Check
from safety_stock.harness.pipeline import PipelineRun, Settings

LAYER = 1
TOL = 1e-9  # 상대·절대 허용오차(같은 산식을 다시 쓴 것이라 반올림 오차만 허용)

# 산식 문서 §1(2) 백분위 등급 경계, §1(4) 배점표, §2(4) 등급별 Z값 계수
CUT_A, CUT_B = 0.75, 0.26
SCORE_TABLE = {
    '단가': {'A': 5, 'B': 3, 'C': 1},
    '회전율': {'A': 10, 'B': 5, 'C': 1},
    '리드타임': {'A': 5, 'B': 3, 'C': 1},
    '품절이력': {'A': 5, 'B': 3, 'C': 1},
}
Z_TABLE = {'A': 1.645, 'B': 1.282, 'C': 1.036}
# 산식 문서 §2(2) Dead Risk 경계(주), §2(3) 결품 위험등급 경계(확률)
DEAD_AT, SLOW_AT = 27, 13
HIGH_AT, MID_AT = 0.5, 0.3

BASES = ('가중평균', '실적기준', 'FCST기준')
VALIDATION_BASES = ('기존수기', *BASES)
# 검증 행의 그룹 None 표시값과 계산대상없음 메모(validate.py와 같은 값. 독립성을 위해 복사하고 테스트가 같은지 확인한다)
NO_GROUP = '미분류'
NOT_CALCULATED = '계산대상없음'
# 실적·FCST기준이 가중평균과 같아야 하는 값(문서 §2(5): ROP·안전재고는 SKU당 하나)
SHARED_FIELDS = {
    'LT평균수요': 'lt_demand', 'LT수요편차': 'lt_sigma', 'Z': 'z', '안전재고': 'safety_stock',
    'ROP': 'rop', '발주': 'order', '현재고Z': 'onhand_z', '결품확률': 'stockout_prob',
}
# 가중평균 기준 단일 값 항목: 검사명 -> BasisResult 필드
WAVG_ITEMS = {
    '가중평균수요': 'demand_week', '수요표준편차': 'sigma_week', 'LT평균수요': 'lt_demand',
    'LT수요편차': 'lt_sigma', 'Z': 'z', '안전재고': 'safety_stock', 'ROP': 'rop', '발주판정': 'order',
}
WAVG_STATE_ITEMS = {
    '재고주수': 'stock_weeks', 'DeadRisk': 'dead_risk', '현재고Z': 'onhand_z',
    '결품확률': 'stockout_prob', '결품위험': 'stockout_risk',
}
GRADE_ITEMS = ('회전율', '단가등급', '회전율등급', '리드타임등급', '점수', '종합점수', '재고등급')
RESULT_ITEMS = (*WAVG_ITEMS, '적정재고일수', '안전재고일수', *WAVG_STATE_ITEMS, '기준별수요', '기준간공유값', '기준별재고주수')


# ---------- 재고등급(문서 §1) ----------

def percentrank_inc(values: list[float], x: float) -> float:
    """엑셀 PERCENTRANK.INC: x보다 작은 값 개수 ÷ (n−1), 소수 셋째 자리 내림. n ≤ 1이면 1.0."""
    n = len(values)
    if n <= 1:
        return 1.0
    smaller = sum(1 for v in values if v < x)
    # 0.26 같은 값이 부동소수 오차로 0.2599…가 되어 한 단계 내려가지 않도록 아주 작은 값을 더해 내린다
    return math.floor(smaller / (n - 1) * 1000 + 1e-9) / 1000


def _abc(rank: float) -> str:
    if rank >= CUT_A:
        return 'A'
    return 'B' if rank >= CUT_B else 'C'


def _input_grade(value) -> str | None:
    g = None if value is None else str(value).strip().upper()
    return g if g in ('A', 'B', 'C') else None


@dataclass(frozen=True)
class _Grade:
    turnover: float | None
    price_grade: str | None
    turnover_grade: str
    lt_grade: str | None
    scores: tuple[int, int, int, int] | None
    total: int | None
    grade: str | None


def independent_grades(pm: dict) -> dict[str, _Grade]:
    """구매마스터 행만으로 재고등급을 다시 계산한다."""
    rows = list(pm.values())

    def turnover(r):
        # 회전율 = FCST ÷ ((기초재고 + 기말재고) ÷ 2). 빈 칸은 0, 분모 0이면 값 없음(README 규칙)
        avg = ((r.begin_stock or 0) + (r.end_stock or 0)) / 2
        return None if avg == 0 else (r.fcst_qty or 0) / avg

    turns = {r.sku: turnover(r) for r in rows}
    prices = [r.price for r in rows if r.price is not None]
    turn_values = [t for t in turns.values() if t is not None]
    lt_values = [r.lead_time_days for r in rows if r.lead_time_days is not None and r.lead_time_days > 0]

    partial = {}
    for r in rows:
        t = turns[r.sku]
        price_grade = _abc(percentrank_inc(prices, r.price)) if r.price is not None else None
        # 회전율을 못 구하면 C(README 규칙)
        turn_grade = _abc(percentrank_inc(turn_values, t)) if t is not None else 'C'
        has_lt = r.lead_time_days is not None and r.lead_time_days > 0
        lt_grade = _abc(percentrank_inc(lt_values, r.lead_time_days)) if has_lt else None
        quality = _input_grade(r.quality_grade)  # 품절이력은 원재료가 없어 입력 등급을 쓴다
        scores = None
        if price_grade and lt_grade and quality:
            scores = (SCORE_TABLE['단가'][price_grade], SCORE_TABLE['회전율'][turn_grade],
                      SCORE_TABLE['리드타임'][lt_grade], SCORE_TABLE['품절이력'][quality])
        partial[r.sku] = (t, price_grade, turn_grade, lt_grade, scores)

    totals = [sum(p[4]) for p in partial.values() if p[4] is not None]
    out = {}
    for sku, (t, pg, tg, lg, scores) in partial.items():
        total = sum(scores) if scores is not None else None
        # 종합 등급 = 종합점수 백분위에 같은 경계(README 규칙)
        grade = _abc(percentrank_inc(totals, total)) if total is not None else None
        out[sku] = _Grade(t, pg, tg, lg, scores, total, grade)
    return out


# ---------- 가중평균수요기준(문서 §2) ----------

def _actual_values(base, sku: str, first: int, last: int) -> list[float]:
    """실적 주차(first ≤ 주차 ≤ last) 출고 값. 빈 칸은 뺀다(README 규칙)."""
    hist = base.sales.by_sku.get(sku)
    if hist is None:
        return []
    cols = [i for i, w in enumerate(base.sales.week_numbers) if first <= w <= last]
    return [hist[i] for i in cols if i < len(hist) and hist[i] is not None]


def _fcst_values(base, sku: str, n: int) -> list[float]:
    """FCST 앞 n주. 빈 칸은 0(README 규칙)."""
    vals = base.fcst.by_sku.get(sku)
    if vals is None:
        return []
    return [0.0 if v is None else v for v in vals[:max(n, 0)]]


def _mean(vals) -> float:
    return statistics.fmean(vals) if vals else 0.0


def _std(vals) -> float:
    return statistics.pstdev(vals) if vals else 0.0  # STDEV.P


def _dead_risk(weeks):
    if weeks is None:
        return None
    return 'Dead' if weeks >= DEAD_AT else 'Slow' if weeks >= SLOW_AT else 'Normal'


def _stockout_risk(prob):
    if prob is None:
        return None
    return 'High' if prob >= HIGH_AT else 'Mid' if prob >= MID_AT else 'Low'


def _days(qty, demand_week):
    """수량 ÷ (주수요 ÷ 7). 수요가 없거나 0이면 비움."""
    if qty is None or not demand_week:
        return None
    return qty / (demand_week / 7)


def independent_sku(base, sku: str, grade: str | None, settings: Settings) -> dict:
    """SKU 하나의 기대값: {'가중평균': {필드: 값}, '실적기준': {...}, 'FCST기준': {...}}."""
    calc = settings.calc
    row = base.pm.get(sku)
    hist = _actual_values(base, sku, calc.actual_first_week, calc.actual_last_week)
    fc = _fcst_values(base, sku, calc.fcst_weeks)
    onhand = base.onhand.get(sku)
    k = base.corrections.get(sku)
    wh = row.weight_actual if row else None
    wf = row.weight_fcst if row else None

    w = dict.fromkeys(('demand_week', 'sigma_week', 'lt_demand', 'lt_sigma', 'z', 'safety_stock', 'rop',
                       'order', 'stock_weeks', 'dead_risk', 'onhand_z', 'stockout_prob', 'stockout_risk'))
    if wh is not None and wf is not None:
        # 가중평균 수요 = 평균(출고×실적가중치) + 평균(FCST×FCST가중치), 표준편차는 STDEV.P 가중합
        demand = _mean([v * wh for v in hist]) + _mean([v * wf for v in fc])
        sigma = _std([v * wh for v in hist]) + _std([v * wf for v in fc])
        w.update(demand_week=demand, sigma_week=sigma, z=Z_TABLE.get(grade))
        lt = row.lead_time_days
        if lt is not None and lt > 0:  # 리드타임 없음·0 이하 → LT 값 비움(README 규칙)
            lt_weeks = lt / 7
            w['lt_demand'] = demand * lt_weeks
            w['lt_sigma'] = sigma * math.sqrt(lt_weeks)
        if w['z'] is not None and w['lt_sigma'] is not None:
            w['safety_stock'] = w['z'] * w['lt_sigma']
            w['rop'] = w['lt_demand'] + w['safety_stock']
        if onhand is not None:
            if w['rop'] is not None:
                w['order'] = 'ORDER' if onhand <= w['rop'] else 'OK'
            if demand:
                w['stock_weeks'] = onhand / demand
            if w['lt_demand'] is not None and w['lt_sigma']:  # LT수요편차 0 → 현재고Z 비움
                w['onhand_z'] = (onhand - w['lt_demand']) / w['lt_sigma']
                w['stockout_prob'] = 1 - statistics.NormalDist().cdf(w['onhand_z'])
        w['dead_risk'] = _dead_risk(w['stock_weeks'])
        w['stockout_risk'] = _stockout_risk(w['stockout_prob'])
    w['target_days'] = _days(w['rop'], w['demand_week'])
    w['ss_days'] = _days(w['safety_stock'], w['demand_week'])

    out = {'가중평균': w}
    # 실적 = 실적 주간 평균 × 보정계수, FCST = 앞 N주 평균 × 보정계수. 보정계수 없음 → 비움(README 규칙)
    for basis, vals in (('실적기준', hist), ('FCST기준', fc)):
        demand = _mean([v * k for v in vals]) if k is not None else None
        out[basis] = {
            'demand_week': demand,
            'target_days': _days(w['rop'], demand),
            'ss_days': _days(w['safety_stock'], demand),
            'stock_weeks': onhand / demand if onhand is not None and demand else None,
        }
    return out


# ---------- 비교와 검사 줄 ----------

def _same(expected, actual) -> bool:
    if expected is None or actual is None:
        return expected is None and actual is None
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)) \
            and not isinstance(expected, bool) and not isinstance(actual, bool):
        # 허용오차: |a-b| <= 1e-9 + 1e-9*|b| (b = 계산 코드 값)
        return abs(expected - actual) <= TOL + TOL * abs(actual)
    return expected == actual


def _fmt(v) -> str:
    if v is None:
        return '(비움)'
    if isinstance(v, float):
        return f'{v:.12g}'
    return str(v)


class _Collector:
    """항목별로 SKU 결과를 모아 실패·검사불가는 SKU마다, 통과는 항목마다 한 줄로 만든다."""

    def __init__(self, names):
        self.fails: dict[str, list[Check]] = {n: [] for n in names}
        self.passed: dict[str, int] = dict.fromkeys(names, 0)

    def compare(self, name: str, sku: str, pairs: list[tuple[str | None, object, object]],
                note: str = '산식 문서 기준 재계산과 다름'):
        """pairs: (라벨, 기대값, 계산값). 하나라도 다르면 그 SKU·항목은 막힘."""
        bad = [(label, e, a) for label, e, a in pairs if not _same(e, a)]
        if not bad:
            self.passed[name] += 1
            return

        def side(i):
            return '; '.join(f'{p[0]}={_fmt(p[i])}' if p[0] else _fmt(p[i]) for p in bad)
        self.fails[name].append(Check(LAYER, name, sku, '막힘', side(1), side(2), note))

    def unavailable(self, name: str, sku: str, note: str):
        self.fails[name].append(Check(LAYER, name, sku, '검사불가', note=note))

    def checks(self) -> list[Check]:
        out = []
        for name, fails in self.fails.items():
            out.extend(fails)
            if self.passed[name]:
                out.append(Check(LAYER, name, '전체', '통과', note=f'{self.passed[name]} SKU 통과'))
        return out


def _check_grades(col: _Collector, run: PipelineRun):
    mine = independent_grades(run.base.pm)
    for sku, g in mine.items():
        code = run.base.grades.get(sku)
        if code is None:
            for name in GRADE_ITEMS:
                col.unavailable(name, sku, '계산 등급 결과 없음')
            continue
        for name, e, a in (('회전율', g.turnover, code.turnover), ('단가등급', g.price_grade, code.price_grade),
                           ('회전율등급', g.turnover_grade, code.turnover_grade),
                           ('리드타임등급', g.lt_grade, code.lt_grade),
                           ('점수', g.scores, tuple(code.scores) if code.scores is not None else None),
                           ('종합점수', g.total, code.total), ('재고등급', g.grade, code.grade)):
            col.compare(name, sku, [(None, e, a)])
    return mine


def _check_results(col: _Collector, run: PipelineRun, settings: Settings, grades: dict[str, _Grade]):
    results = {r.inputs.sku: r for r in run.results}
    for sku in [s for s in run.base.pm if s not in results]:
        for name in RESULT_ITEMS:
            col.unavailable(name, sku, '산출결과에 SKU 없음')

    for sku, r in results.items():
        missing = [b for b in BASES if b not in r.bases]
        if missing:
            for name in RESULT_ITEMS:
                col.unavailable(name, sku, f"기준 결과 없음: {', '.join(missing)}")
            continue
        g = grades.get(sku)
        exp = independent_sku(run.base, sku, g.grade if g else None, settings)
        w, rw = exp['가중평균'], r.bases['가중평균']

        for name, field in WAVG_ITEMS.items():
            col.compare(name, sku, [(None, w[field], getattr(rw, field))])
        for name, field in (('적정재고일수', 'target_days'), ('안전재고일수', 'ss_days')):
            col.compare(name, sku, [(b, exp[b][field], getattr(r.bases[b], field)) for b in BASES])
        for name, field in WAVG_STATE_ITEMS.items():
            col.compare(name, sku, [(None, w[field], getattr(rw, field))])
        col.compare('기준별수요', sku, [(b, exp[b]['demand_week'], r.bases[b].demand_week) for b in BASES[1:]],
                    note='실적·FCST기준 주수요(평균 × 보정계수)')
        col.compare('기준간공유값', sku, [(f'{b} {label}', getattr(rw, field), getattr(r.bases[b], field))
                                       for b in BASES[1:] for label, field in SHARED_FIELDS.items()],
                    note='기대값=가중평균 값, 계산값=실적·FCST기준 값(문서 §2(5) SKU당 하나)')
        col.compare('기준별재고주수', sku, [(b, exp[b]['stock_weeks'], r.bases[b].stock_weeks)
                                         for b in BASES[1:]],
                    note='현재고 ÷ 그 기준 주수요(README 규칙)')


def _expected_metrics(rows) -> dict[tuple[str, str], tuple]:
    """검증 행에서 (범위, 기준) -> (수요 SKU 수, WAPE, 편향, LT SKU 수, 방어율)을 다시 합산한다."""
    groups: list[str] = []
    for r in rows:
        g = r.group or NO_GROUP
        if r.memo != NOT_CALCULATED and g not in groups:  # 계산대상없음 행만으로 그룹을 만들지 않는다
            groups.append(g)
    common_demand = [r for r in rows if all(r.checks[b].error_week is not None for b in BASES)]
    common_lt = [r for r in rows if all(r.checks[b].covered is not None for b in VALIDATION_BASES)]
    scopes = [('전체', rows, rows), ('공통', common_demand, common_lt)]
    for g in groups:
        scopes.append((g, [r for r in common_demand if (r.group or NO_GROUP) == g],
                       [r for r in common_lt if (r.group or NO_GROUP) == g]))
    out = {}
    for scope, demand_rows, lt_rows in scopes:
        for b in VALIDATION_BASES:
            pairs = [(r.checks[b].error_week, r.actual_week_avg) for r in demand_rows
                     if r.checks[b].error_week is not None and r.actual_week_avg is not None]
            total = sum(a for _, a in pairs)
            wape = bias = None
            if pairs and total != 0:
                wape = sum(abs(e) for e, _ in pairs) / total
                bias = sum(e for e, _ in pairs) / total
            flags = [r.checks[b].covered for r in lt_rows if r.checks[b].covered is not None]
            out[(scope, b)] = (len(pairs), wape, bias, len(flags),
                               sum(1 for f in flags if f) / len(flags) if flags else None)
    return out


def check_metrics(run: PipelineRun) -> list[Check]:
    """검증 요약 지표(WAPE·편향·결품방어율·SKU수)를 검증 행에서 다시 합산해 run.metrics와 맞춘다."""
    names = ('WAPE', '편향', '결품방어율', 'SKU수')
    col = _Collector(names)
    expected = _expected_metrics(run.validation)
    actual = {(m.scope, m.basis): m for m in run.metrics}
    for key, (n_d, wape, bias, n_l, cov) in expected.items():
        target = f'{key[0]}/{key[1]}'
        m = actual.get(key)
        if m is None:
            for name in names:
                col.fails[name].append(Check(LAYER, name, target, '막힘', note='검증 요약에 이 범위·기준이 없음'))
            continue
        col.compare('WAPE', target, [(None, wape, m.wape)])
        col.compare('편향', target, [(None, bias, m.bias)])
        col.compare('결품방어율', target, [(None, cov, m.coverage)])
        col.compare('SKU수', target, [('수요', n_d, m.n_demand), ('LT', n_l, m.n_lt)])
    for key in actual.keys() - expected.keys():
        for name in names:
            col.fails[name].append(Check(LAYER, name, f'{key[0]}/{key[1]}', '막힘',
                                         note='행에서 다시 만든 범위에 없는 요약 줄'))
    return col.checks()


def check_formulas(run: PipelineRun, settings: Settings) -> list[Check]:
    """1겹 검사 줄 목록. 문서 산식과 다르면 막힘, 비교할 결과가 없으면 검사불가."""
    col = _Collector((*GRADE_ITEMS, *RESULT_ITEMS))
    grades = _check_grades(col, run)
    _check_results(col, run, settings, grades)
    return [*col.checks(), *check_metrics(run)]
