from dataclasses import replace

from safety_stock.harness.pipeline import clone_wb, run_pipeline
from safety_stock.harness.sanity import check_inputs, check_results
from safety_stock.inventory_days.calc import BasisResult
from safety_stock.inventory_days.validate import SummaryMetric


def _named(checks, name, status=None):
    return [c for c in checks if c.name == name and (status is None or c.status == status)]


def _find_col(ws, title, row=1):
    return next(c.column for c in ws[row] if c.value == title)


def test_clean_books_no_warnings(books, default_settings):
    base, actual = books
    checks = check_inputs(base, actual, default_settings)
    assert checks and all(c.layer == 2 for c in checks)
    assert not [c for c in checks if c.status != '통과']


def test_duplicate_sku_flagged(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['W30 구매마스터']
    ws.append([cell.value for cell in ws[2]])  # F1 행을 한 번 더
    hits = _named(check_inputs(base, actual, default_settings), '중복 SKU', '경고')
    assert hits and '첫 행' in hits[0].note


def test_onhand_duplicates_not_flagged(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['0824_01 현재고']
    ws.append(['F1', 10])
    assert not _named(check_inputs(base, actual, default_settings), '중복 SKU', '경고')


def test_text_cell_flagged(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['W30 구매마스터']
    ws.cell(row=2, column=_find_col(ws, '실적 가중치'), value='abc')
    hits = _named(check_inputs(base, actual, default_settings), '글자 칸', '경고')
    assert len(hits) == 1 and hits[0].target == 'W30 구매마스터!E2' and hits[0].actual == 'abc'


def test_excel_error_strings_flagged(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['W30 구매마스터']
    ws.cell(row=3, column=_find_col(ws, '구매단가'), value='#N/A')
    checks = check_inputs(base, actual, default_settings)
    assert len(_named(checks, '오류값 칸', '경고')) == 1
    assert not _named(checks, '글자 칸', '경고')


def test_missing_validation_week_blocked(books, default_settings):
    base, actual = books[0], clone_wb(books[1])
    ws = actual['출고실적']
    ws.delete_cols(_find_col(ws, 'WK43'))
    hits = _named(check_inputs(base, actual, default_settings), '검증 주차 없음', '막힘')
    assert len(hits) == 1 and 'WK43' in hits[0].actual


def test_negative_value_warns(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    base['Sales_WMS 출고'].cell(row=2, column=3, value=-5)
    assert _named(check_inputs(base, actual, default_settings), '음수 값', '경고')


def test_weight_sum_and_correction_range(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['W30 구매마스터']
    ws.cell(row=2, column=_find_col(ws, '실적 가중치'), value=0.9)
    base['Summary_가중평균수요기준'].cell(row=2, column=3, value=4)
    checks = check_inputs(base, actual, default_settings)
    assert _named(checks, '가중치 합', '경고')
    assert _named(checks, '보정계수 범위', '경고')


def test_missing_sheet_does_not_raise(books, default_settings):
    base, actual = clone_wb(books[0]), books[1]
    del base['0824_02 SCM FCST']
    check_inputs(base, actual, default_settings)


def _run(books, default_settings):
    return run_pipeline(books[0], books[1], default_settings)


def test_clean_results_pass(books, default_settings):
    checks = check_results(_run(books, default_settings))
    assert not [c for c in checks if c.status == '막힘']


def test_negative_target_days_blocked(books, default_settings):
    run = _run(books, default_settings)
    res = run.results[0]
    bad = replace(res.bases['가중평균'], target_days=-1.0)
    res.bases['가중평균'] = bad
    assert _named(check_results(run), '적정재고일수 음수', '막힘')


def test_target_days_over_limit_warns(books, default_settings):
    run = _run(books, default_settings)
    res = run.results[0]
    res.bases['가중평균'] = replace(res.bases['가중평균'], target_days=400.0)
    assert _named(check_results(run), '적정재고일수 과대', '경고')


def test_probability_out_of_range_blocked(books, default_settings):
    run = _run(books, default_settings)
    res = run.results[0]
    res.bases['가중평균'] = replace(res.bases['가중평균'], stockout_prob=1.5)
    assert _named(check_results(run), '결품확률 범위', '막힘')


def _metric(scope, wape=None, coverage=None):
    return SummaryMetric(scope, '가중평균', 5, wape, None, 5, coverage, None)


def test_wape_limit_only_overall_scopes(books, default_settings):
    run = _run(books, default_settings)
    group = replace(run, metrics=[_metric('FLT', wape=1.5)])
    assert not _named(check_results(group), 'WAPE 과대', '경고')
    overall = replace(run, metrics=[_metric('전체', wape=1.5)])
    assert _named(check_results(overall), 'WAPE 과대', '경고')
    neg = replace(run, metrics=[_metric('FLT', wape=-0.1)])
    assert _named(check_results(neg), 'WAPE 음수', '막힘')


def test_low_coverage_only_overall(books, default_settings):
    run = _run(books, default_settings)
    assert _named(check_results(replace(run, metrics=[_metric('전체', coverage=0.2)])),
                  '결품방어율 낮음', '경고')
    assert not _named(check_results(replace(run, metrics=[_metric('FLT', coverage=0.2)])),
                      '결품방어율 낮음', '경고')


def test_excluded_ratio_warns(books, default_settings):
    from safety_stock.inventory_days.validate import BasisCheck
    run = _run(books, default_settings)
    rows = [replace(r, checks={**r.checks, '가중평균': BasisCheck(None, None, None, None, None, excluded='x')})
            for r in run.validation]
    assert _named(check_results(replace(run, validation=rows)), '채점 제외 비율', '경고')
    assert _named(check_results(run), '채점 제외 비율', '통과')
