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


def test_warning_scenario_ignores_preexisting_warning(books, default_settings, tmp_path):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['W30 구매마스터']
    ws.cell(row=_row(ws, 'M2'), column=_col(ws, '구매단가')).value = 'abc'  # 원본에 이미 '글자 칸' 경고(M2)
    original = run_pipeline(base, actual, default_settings)
    ctx = shake._Context(base, actual, default_settings, original, tmp_path, pick_target(original))

    def miss(base_wb, actual_wb, sku):
        ws2 = base_wb['W30 구매마스터']
        ws2.cell(row=_row(ws2, sku), column=_col(ws2, '구매단가')).value = 5000  # 대상에 글자를 넣지 않음

    fake = Scenario(96, '빗나간 흔들기', '경고:글자 칸', miss)
    result = next(c for c in shake._run_scenario(fake, ctx) if c.name == '#96 빗나간 흔들기')
    assert result.status == '막힘' and '새 경고 0건' in result.actual
    # 진짜 14번은 대상 칸의 새 경고로 통과
    real = run_shake(base, actual, default_settings, original, tmp_path, only={14})
    assert real[0].status == '통과' and 'E2' in real[0].actual


def _blank_future_cols(base, weeks):
    ws = base['Sales_WMS 출고']
    for w in weeks:
        ws.cell(row=1, column=ws.max_column + 1).value = f'WK{w}'  # 제목만 있고 값은 빈 열


def test_future_weeks_blank_falls_back_to_big_value(books, default_settings, tmp_path):
    base, actual = clone_wb(books[0]), books[1]
    _blank_future_cols(base, (35, 36))
    mutated = clone_wb(base)
    shake._double_future(default_settings)(mutated, actual, None)
    ws = mutated['Sales_WMS 출고']
    col = _col(ws, 'WK35')
    assert ws.cell(row=2, column=col).value == 1e6
    original = run_pipeline(base, actual, default_settings)
    checks = run_shake(base, actual, default_settings, original, tmp_path, only={21})
    assert all(c.status == '통과' for c in checks)


def test_holdout_weeks_absent_unverifiable(books, default_settings, tmp_path):
    from dataclasses import replace
    settings = replace(default_settings, holdout_weeks=range(50, 55))  # 실제 출고 파일에 없는 주차
    base, actual = books
    original = run_pipeline(base, actual, settings)
    checks = run_shake(base, actual, settings, original, tmp_path, only={20})
    assert len(checks) == 1 and checks[0].status == '검사불가' and 'holdout' in checks[0].note


def test_spike_scenario_passes_when_actual_weight_is_zero(books, default_settings, tmp_path):
    base, actual = clone_wb(books[0]), books[1]
    ws = base['W30 구매마스터']
    ws.cell(row=_row(ws, 'F1'), column=_col(ws, '실적 가중치')).value = 0
    ws.cell(row=_row(ws, 'F1'), column=_col(ws, 'FCST 가중치')).value = 1
    original = run_pipeline(base, actual, default_settings)
    assert pick_target(original) == 'F1'
    checks = run_shake(base, actual, default_settings, original, tmp_path, only={16})
    assert checks[0].status == '통과', checks[0].actual


def test_cli_scenario_catches_system_exit_and_checks_message(books, default_settings, tmp_path, monkeypatch):
    import safety_stock.__main__ as main_mod
    ctx = _ctx(books, default_settings, tmp_path)
    sc = next(s for s in SCENARIOS if s.no == 4)

    def exits(argv):
        raise SystemExit(2)

    monkeypatch.setattr(main_mod, 'main', exits)
    res = shake._run_cli(sc, ctx, '전체')
    assert res[0].status == '막힘'  # 메시지에 --actual-last-week가 없으면 통과 아님

    monkeypatch.setattr(main_mod, 'main', lambda argv: (print('입력 오류: --actual-last-week 겹침'), 2)[1])
    assert shake._run_cli(sc, ctx, '전체')[0].status == '통과'


def test_search_scenario_unverifiable_when_no_choices(books, default_settings, tmp_path, monkeypatch):
    ctx = _ctx(books, default_settings, tmp_path)
    sc = next(s for s in SCENARIOS if s.no == 20)

    class Empty:
        choices = []

    monkeypatch.setattr(shake, 'run_search_wb', lambda *a, **k: Empty())
    res = shake._run_scenario(sc, ctx)
    assert res[0].status == '검사불가'
