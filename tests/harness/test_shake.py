import time

from safety_stock.harness import shake
from safety_stock.harness.pipeline import clone_wb, run_pipeline
from safety_stock.harness.shake import SCENARIOS, Scenario, pick_target, run_shake


def _col(ws, title, row=1):
    return next(c.column for c in ws[row] if c.value == title)


def _row(ws, sku, col=1):
    return next(r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=col).value == sku)


def test_scenario_numbers_match_spec():
    assert [s.no for s in SCENARIOS] == list(range(1, 22))
    kinds = {s.no: s.kind for s in SCENARIOS}
    assert kinds[4] == 'cli' and kinds[19] == 'twice' and kinds[20] == 'search'
    assert all(k == 'pipeline' for n, k in kinds.items() if n not in (4, 19, 20))
    assert {s.no for s in SCENARIOS if s.rank_affecting} == {7, 8}
    expects = {s.no: s.expect for s in SCENARIOS}
    assert all(expects[n] == '입력오류' for n in (1, 2, 3, 4))
    assert expects[5] == '메모:가중치없음' and expects[6] == '메모:가중치합오류'
    assert expects[7] == '메모:리드타임없음' and expects[8] == '메모:리드타임없음+경고:음수 값'
    assert expects[9] == expects[10] == '메모:보정계수이상' and expects[11] == '메모:보정계수없음'
    assert expects[12] == '메모:실적없음' and expects[13] == '메모:FCST없음'
    assert expects[14] == '경고:글자 칸' and expects[15] == '경고:중복 SKU'
    assert expects[16] == '산식통과'
    assert all(expects[n] == '불변' for n in (17, 18, 19, 20, 21))


def test_pick_target_first_clean_sku(books, default_settings):
    run = run_pipeline(*books, default_settings)
    assert pick_target(run) == 'F1'


def test_all_scenarios_pass_on_clean_books(books, default_settings, tmp_path):
    base, actual = books
    original = run_pipeline(base, actual, default_settings)
    start = time.perf_counter()
    checks = run_shake(base, actual, default_settings, original, tmp_path)
    print(f'3겹 전체 소요: {time.perf_counter() - start:.2f}초')
    results = [c for c in checks if not c.name.endswith(' 격리')]
    assert [c.name.split()[0] for c in results] == [f'#{n}' for n in range(1, 22)]
    assert all(c.layer == 3 for c in checks)
    bad = [(c.name, c.actual, c.note) for c in checks if c.status != '통과']
    assert not bad
    # pipeline 종류(4·19·20번 제외)는 격리 한 줄씩
    assert len(checks) - len(results) == 18


def test_input_books_not_modified(books, default_settings, tmp_path):
    base, actual = books
    original = run_pipeline(base, actual, default_settings)
    run_shake(base, actual, default_settings, original, tmp_path, only={1, 2, 5, 13, 17, 21})
    again = run_pipeline(base, actual, default_settings)
    assert [r.bases for r in again.results] == [r.bases for r in original.results]
    assert 'W30 구매마스터' in base.sheetnames


def _ctx(books, default_settings, tmp_path):
    base, actual = books
    original = run_pipeline(base, actual, default_settings)
    return shake._Context(base, actual, default_settings, original, tmp_path, pick_target(original))


def test_wrong_expectation_blocks(books, default_settings, tmp_path):
    def blank_weight(base, actual, sku):
        ws = base['W30 구매마스터']
        ws.cell(row=_row(ws, sku), column=_col(ws, '실적 가중치')).value = None

    fake = Scenario(99, '가짜', '메모:없는메모', blank_weight)
    checks = shake._run_scenario(fake, _ctx(books, default_settings, tmp_path))
    result = next(c for c in checks if c.name == '#99 가짜')
    assert result.status == '막힘' and '가중치없음' in result.actual


def test_isolation_detects_leak(books, default_settings, tmp_path):
    def zero_two(base, actual, sku):
        ws = base['Summary_가중평균수요기준']
        ws.cell(row=_row(ws, sku), column=3, value=0)
        ws.cell(row=_row(ws, 'M2'), column=3, value=0)  # 대상이 아닌 SKU까지 건드림

    fake = Scenario(98, '새는 흔들기', '메모:보정계수이상', zero_two)
    checks = shake._run_scenario(fake, _ctx(books, default_settings, tmp_path))
    status = {c.name: c for c in checks}
    assert status['#98 새는 흔들기'].status == '통과'
    assert status['#98 격리'].status == '막힘' and 'M2' in status['#98 격리'].actual


def test_unexpected_exception_blocks_only_that_scenario(books, default_settings, tmp_path):
    def boom(base, actual, sku):
        raise ZeroDivisionError('일부러')

    fake = Scenario(97, '터짐', '불변', boom)
    checks = shake._run_scenario(fake, _ctx(books, default_settings, tmp_path))
    assert len(checks) == 1 and checks[0].status == '막힘' and 'ZeroDivisionError' in checks[0].note


def test_no_target_gives_unverifiable(books, default_settings, tmp_path):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['Summary_가중평균수요기준']
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=3).value = None  # 모든 SKU 보정계수없음 → 메모 없는 SKU 없음
    original = run_pipeline(base, actual, default_settings)
    assert pick_target(original) is None
    checks = run_shake(base, actual, default_settings, original, tmp_path, only={5, 13, 19})
    status = {c.name.split()[0]: c.status for c in checks if not c.name.endswith(' 격리')}
    assert status == {'#5': '검사불가', '#13': '검사불가', '#19': '통과'}
