"""8/24 시점 계산값과 이후 실제 출고를 비교하는 사후 검증. 입출력 없는 순수 함수.

실제 출고는 검증에만 쓰고 계산 입력에는 쓰지 않는다.
"""
import math
import statistics
from dataclasses import dataclass, replace

from safety_stock.common.xlsx import InputError
from safety_stock.inventory_days.calc import BASES, CORRECTION_MAX, SkuResult
from safety_stock.inventory_days.loader import WeeklySales

VALIDATION_BASES = ('기존수기',) + BASES
_NO_GROUP = '미분류'
NOT_CALCULATED = '계산대상없음'  # 실제 출고 파일에만 있는 SKU의 메모


@dataclass(frozen=True)
class BasisCheck:
    target_qty: float | None
    predicted_week: float | None
    error_week: float | None
    covered: bool | None
    actual_days: float | None
    excluded: str | None = None  # 입력 데이터가 없어 채점에서 뺀 사유
    error_share: float | None = None  # 오차기여율: |수요오차| / 그 기준 '전체' Σ|수요오차|


@dataclass(frozen=True)
class ValidationRow:
    sku: str
    group: str | None
    lead_time_days: float | None
    actual_week_avg: float | None
    actual_lt_demand: float | None
    checks: dict[str, BasisCheck]
    memo: str | None


@dataclass(frozen=True)
class SummaryMetric:
    scope: str
    basis: str
    n_demand: int
    wape: float | None
    bias: float | None
    n_lt: int
    coverage: float | None
    median_actual_days: float | None


def lt_window_demand(weekly: list[float], lead_time_days: float | None) -> float | None:
    """리드타임 기간의 실제 수요: 앞 floor(d/7)주 합 + 다음 주 × (d mod 7)/7."""
    if lead_time_days is None or lead_time_days <= 0 or lead_time_days > 7 * len(weekly):
        return None
    full = math.floor(lead_time_days / 7)
    rest = lead_time_days - 7 * full
    total = sum(weekly[:full])
    if rest > 0:
        total += weekly[full] * rest / 7
    return total


def _empty_checks() -> dict[str, BasisCheck]:
    return {b: BasisCheck(None, None, None, None, None) for b in VALIDATION_BASES}


def _with_error_shares(rows: list[ValidationRow]) -> list[ValidationRow]:
    """기준별로 각 SKU의 |수요오차|가 전체 Σ|수요오차|에서 차지하는 비율을 채운다."""
    totals = {b: sum(abs(r.checks[b].error_week) for r in rows if r.checks[b].error_week is not None)
              for b in VALIDATION_BASES}
    out = []
    for r in rows:
        checks = {}
        for b, c in r.checks.items():
            share = abs(c.error_week) / totals[b] if c.error_week is not None and totals[b] > 0 else None
            checks[b] = replace(c, error_share=share)
        out.append(replace(r, checks=checks))
    return out


def validate(results: list[SkuResult], actual: WeeklySales, weeks: range) -> list[ValidationRow]:
    """SKU별로 기준마다 목표 재고량·예측 오차·LT 수요 방어 여부·실제 재고일수를 구한다.

    실제 출고 파일에만 있는 SKU는 메모 '계산대상없음'으로 끝에 붙인다(채점 값은 모두 None).
    """
    if len(weeks) == 0:
        raise InputError('검증 주차 범위가 비어 있습니다')
    missing = [w for w in weeks if w not in actual.week_numbers]
    if missing:
        raise InputError(f'실제 출고 파일에 검증 주차가 없습니다: {missing}')
    cols = [actual.week_numbers.index(w) for w in weeks]

    rows = []
    for res in results:
        inp = res.inputs
        series = actual.by_sku.get(inp.sku)
        if series is None:
            rows.append(ValidationRow(inp.sku, inp.group, inp.lead_time_days,
                                      None, None, _empty_checks(), '실적파일없음'))
            continue
        weekly = [(series[i] if i < len(series) and series[i] is not None else 0.0) for i in cols]
        week_avg = statistics.fmean(weekly) if weekly else None
        lt_demand = lt_window_demand(weekly, inp.lead_time_days)

        targets: dict[str, tuple[float | None, float | None]] = {}
        weighted_demand = res.bases['가중평균'].demand_week
        weighted_lt_demand = res.bases['가중평균'].lt_demand
        manual = None
        # 기존 값은 안전재고 일수(리드타임 수요 미포함): 목표 = LT 수요 + 안전재고 일수 × 일평균수요
        if (inp.current_ss_days is not None and weighted_demand is not None
                and weighted_lt_demand is not None):
            manual = weighted_lt_demand + inp.current_ss_days * (weighted_demand / 7)
        targets['기존수기'] = (manual, None)
        for b in BASES:
            targets[b] = (res.bases[b].rop, res.bases[b].demand_week)

        no_actual = res.actual_mean is None
        no_fcst = res.fcst_mean is None
        both = ', '.join(r for r, f in (('실적없음', no_actual), ('FCST없음', no_fcst)) if f) or None
        k = inp.correction
        bad_k = '보정계수이상' if k is not None and (k == 0 or k > CORRECTION_MAX) else None
        # 산식 문서 §2(5): ROP(목표재고량)는 SKU별로 하나(가중평균)이고 세 기준이 함께 쓴다.
        # 그래서 결품 방어·실제 기준 재고일수 채점 제외는 모든 기준이 가중평균과 같은 사유를 따른다.
        lt_reasons = {b: both for b in VALIDATION_BASES}
        # 수요 오차는 기준마다 예측 수요가 다르므로 그 기준의 입력으로 제외한다.
        # 보정계수 이상치는 보정계수를 쓰는 실적·FCST기준 수요만 뺀다(다른 사유가 있으면 그 사유 우선)
        # 보정계수가 없으면 실적·FCST기준 수요를 만들 수 없으므로 수요 오차에서 뺀다
        bad_k = bad_k or ('보정계수없음' if k is None else None)
        demand_reasons = {'기존수기': both, '가중평균': both,
                          '실적기준': '실적없음' if no_actual else bad_k,
                          'FCST기준': 'FCST없음' if no_fcst else bad_k}

        checks = {}
        for b, (target, predicted) in targets.items():
            lt_r, dm_r = lt_reasons[b], demand_reasons[b]
            if lt_r and dm_r:
                # 양쪽 다 빠지면 두 사유를 순서대로 합치되 겹치는 사유는 한 번만 적는다
                parts = [p for r in (dm_r, lt_r) for p in r.split(', ')]
                reason = ', '.join(dict.fromkeys(parts))
                checks[b] = BasisCheck(None, None, None, None, None, reason)
                continue
            if lt_r:
                target = None
            if dm_r:
                predicted = None
            error = predicted - week_avg if predicted is not None and week_avg is not None else None
            covered = target >= lt_demand if target is not None and lt_demand is not None else None
            days = target / (week_avg / 7) if target is not None and week_avg is not None and week_avg > 0 else None
            # 한쪽만 제외되면 어느 쪽인지 사유에 적는다
            note = f'{dm_r}(수요오차만)' if dm_r else (f'{lt_r}(결품방어만)' if lt_r else None)
            checks[b] = BasisCheck(target, predicted, error, covered, days, note)
        rows.append(ValidationRow(inp.sku, inp.group, inp.lead_time_days,
                                  week_avg, lt_demand, checks, None))

    calculated = {res.inputs.sku for res in results}
    for sku, series in actual.by_sku.items():
        if sku in calculated:
            continue
        weekly = [(series[i] if i < len(series) and series[i] is not None else 0.0) for i in cols]
        rows.append(ValidationRow(sku, None, None, statistics.fmean(weekly), None,
                                  _empty_checks(), NOT_CALCULATED))
    return _with_error_shares(rows)


def _metric(scope: str, basis: str, demand_rows: list[ValidationRow],
            lt_rows: list[ValidationRow]) -> SummaryMetric:
    pairs = [(r.checks[basis].error_week, r.actual_week_avg) for r in demand_rows
             if r.checks[basis].error_week is not None and r.actual_week_avg is not None]
    total_actual = sum(a for _, a in pairs)
    wape = bias = None
    if pairs and total_actual != 0:
        wape = sum(abs(e) for e, _ in pairs) / total_actual
        bias = sum(e for e, _ in pairs) / total_actual
    covered = [r.checks[basis].covered for r in lt_rows if r.checks[basis].covered is not None]
    days = [r.checks[basis].actual_days for r in lt_rows if r.checks[basis].actual_days is not None]
    return SummaryMetric(
        scope=scope, basis=basis, n_demand=len(pairs), wape=wape, bias=bias,
        n_lt=len(covered), coverage=sum(covered) / len(covered) if covered else None,
        median_actual_days=statistics.median(days) if days else None,
    )


def summarize(rows: list[ValidationRow]) -> list[SummaryMetric]:
    """'전체', '공통', 품목그룹별로 기준마다 WAPE·편향·방어율·실제 재고일수 중앙값을 낸다.

    '전체'는 기준별로 채점 가능한 SKU를 모두 쓴다(기준마다 SKU 수가 다를 수 있다).
    '공통'은 기준 간 비교용이다. 수요 지표는 세 산식 기준 모두 오차가 있는 SKU만,
    LT 지표는 네 기준 모두 방어 여부가 있는 SKU만 쓴다.
    품목그룹 범위는 '공통'의 SKU를 그 그룹으로 거른 것이다.
    """
    groups: list[str] = []
    for r in rows:
        g = r.group or _NO_GROUP
        if r.memo != NOT_CALCULATED and g not in groups:  # 계산대상없음 행만으로 그룹을 만들지 않는다
            groups.append(g)
    common_demand = [r for r in rows if all(r.checks[b].error_week is not None for b in BASES)]
    common_lt = [r for r in rows if all(r.checks[b].covered is not None for b in VALIDATION_BASES)]
    scopes = [('전체', rows, rows), ('공통', common_demand, common_lt)]
    for g in groups:
        scopes.append((g, [r for r in common_demand if (r.group or _NO_GROUP) == g],
                       [r for r in common_lt if (r.group or _NO_GROUP) == g]))
    return [_metric(scope, b, d, lt) for scope, d, lt in scopes for b in VALIDATION_BASES]
