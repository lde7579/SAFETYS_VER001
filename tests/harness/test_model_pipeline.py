from safety_stock.harness.model import Check, verdict
from safety_stock.harness.pipeline import clone_wb, run_pipeline, run_search_wb


def _c(status):
    return Check(1, '검사', '대상', status)


def test_verdict_codes():
    assert verdict([]) == ('통과', 0)
    assert verdict([_c('통과')]) == ('통과', 0)
    assert verdict([_c('통과'), _c('검사불가')]) == ('경고', 1)
    assert verdict([_c('경고')]) == ('경고', 1)
    assert verdict([_c('경고'), _c('막힘'), _c('검사불가')]) == ('막힘', 2)


def test_run_pipeline_matches_report_path(books, default_settings):
    base_wb, actual_wb = books
    run = run_pipeline(base_wb, actual_wb, default_settings)
    assert len(run.results) == 6
    assert len(run.validation) == 6
    total = [m for m in run.metrics if m.scope == '전체']
    assert len(total) == 4


def test_clone_is_independent(books):
    base_wb, _ = books
    copy = clone_wb(base_wb)
    sheet = 'W30 구매마스터'
    before = base_wb[sheet]['E2'].value
    copy[sheet]['E2'] = 0.123
    assert base_wb[sheet]['E2'].value == before != 0.123


def test_run_search_wb(books, default_settings, tmp_path):
    base_wb, actual_wb = books
    res = run_search_wb(base_wb, actual_wb, default_settings, tmp_path)
    assert res.choices


def test_books_have_enough_unmemoed_skus(books, default_settings):
    run = run_pipeline(*books, default_settings)
    assert sum(1 for r in run.validation if not r.memo) >= 4
