from dataclasses import replace
from pathlib import Path

from safety_stock.harness import formula
from safety_stock.harness.formula import check_formulas
from safety_stock.harness.pipeline import Settings, clone_wb, run_pipeline
from safety_stock.inventory_days.calc import CalcSettings


def _bad(checks):
    return [c for c in checks if c.status in ('막힘', '검사불가')]


def _blocked(checks, name, target):
    return any(c.name == name and c.status == '막힘' and c.target == target for c in checks)


def _replace_wavg(result, **changes):
    """SKU 결과의 가중평균 기준 값만 바꾼 사본."""
    bases = dict(result.bases)
    bases['가중평균'] = replace(bases['가중평균'], **changes)
    return replace(result, bases=bases)


def test_clean_run_passes(books, default_settings):
    run = run_pipeline(*books, default_settings)
    checks = check_formulas(run, default_settings)
    assert _bad(checks) == []
    assert all(c.layer == 1 for c in checks)
    passed = {c.name for c in checks if c.status == '통과'}
    # 문서 산식 항목이 모두 한 줄 이상 통과로 나온다
    for name in ('회전율', '단가등급', '회전율등급', '리드타임등급', '점수', '종합점수', '재고등급',
                 '가중평균수요', '수요표준편차', 'LT평균수요', 'LT수요편차', 'Z', '안전재고', 'ROP',
                 '발주판정', '적정재고일수', '안전재고일수', '재고주수', 'DeadRisk', '현재고Z',
                 '결품확률', '결품위험', '기준별수요', '기준간공유값', '기준별재고주수'):
        assert name in passed, name
    rop = next(c for c in checks if c.name == 'ROP')
    assert rop.target == '전체' and rop.note == '6 SKU 통과'


def test_tampered_rop_blocked(books, default_settings):
    run = run_pipeline(*books, default_settings)
    target = run.results[1]
    bad = _replace_wavg(target, rop=target.bases['가중평균'].rop + 1)
    run = replace(run, results=[bad if r is target else r for r in run.results])
    checks = check_formulas(run, default_settings)
    assert _blocked(checks, 'ROP', target.inputs.sku)


def test_tampered_grade_blocked(books, default_settings):
    run = run_pipeline(*books, default_settings)
    sku = 'F1'
    g = run.base.grades[sku]
    grades = dict(run.base.grades)
    grades[sku] = replace(g, grade='C' if g.grade != 'C' else 'A')
    run = replace(run, base=replace(run.base, grades=grades))
    checks = check_formulas(run, default_settings)
    assert _blocked(checks, '재고등급', sku)


def test_wrong_z_table_blocked(books, default_settings):
    run = run_pipeline(*books, default_settings)
    target = next(r for r in run.results if r.bases['가중평균'].z == 1.645)
    bad = _replace_wavg(target, z=1.6)
    run = replace(run, results=[bad if r is target else r for r in run.results])
    checks = check_formulas(run, default_settings)
    assert _blocked(checks, 'Z', target.inputs.sku)


def test_leak_blocked(books, default_settings):
    # 실적 마지막 주차를 31로 두고, WK32~34까지 섞어 계산한 결과를 끼워 넣는다
    settings31 = replace(default_settings, calc=CalcSettings(actual_first_week=1, actual_last_week=31,
                                                             fcst_weeks=13))
    run = run_pipeline(*books, settings31)
    leaked = run.base.results(default_settings.calc)[0]
    assert leaked.inputs.sku == run.results[0].inputs.sku
    assert leaked.actual_mean != run.results[0].actual_mean
    run = replace(run, results=[leaked, *run.results[1:]])
    checks = check_formulas(run, settings31)
    assert _blocked(checks, '가중평균수요', leaked.inputs.sku)
    # 끼워 넣지 않은 SKU는 그대로 통과
    assert not any(c.status == '막힘' and c.target != leaked.inputs.sku for c in checks)


def test_doc_silent_rules_follow_code_rules(books, default_settings):
    base_wb, actual_wb = books
    base_wb = clone_wb(base_wb)
    pm = base_wb['W30 구매마스터']
    pm['G3'] = 0                          # F2 리드타임 0
    pm['J4'] = 0                          # F3 기초·기말재고 0 → 회전율 분모 0
    pm['K4'] = 0
    base_wb['Summary_가중평균수요기준']['C5'] = None  # F4 보정계수 없음
    run = run_pipeline(base_wb, actual_wb, default_settings)
    by_sku = {r.inputs.sku: r for r in run.results}
    assert by_sku['F2'].bases['가중평균'].rop is None
    assert run.base.grades['F3'].turnover_grade == 'C'
    assert by_sku['F4'].bases['실적기준'].demand_week is None
    checks = check_formulas(run, default_settings)
    assert _bad(checks) == []


def test_formula_module_independent():
    import ast
    tree = ast.parse(Path(formula.__file__).read_text(encoding='utf-8'))
    paths = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            paths |= {a.name for a in node.names}
        elif isinstance(node, ast.ImportFrom) and node.module:
            paths |= {node.module, *(f'{node.module}.{a.name}' for a in node.names)}
    banned = {'safety_stock.inventory_days.calc', 'safety_stock.purchase_master.grade',
              'safety_stock.inventory_days.validate'}
    assert not paths & banned, paths & banned


def test_no_group_label_matches_validate():
    from safety_stock.inventory_days import validate
    assert formula.NO_GROUP == validate._NO_GROUP
    assert formula.NOT_CALCULATED == validate.NOT_CALCULATED


def test_sku_not_in_master_recomputed(books, default_settings):
    base_wb, actual_wb = books
    base_wb = clone_wb(base_wb)
    # 구매마스터에는 없고 출고·FCST·현재고·보정계수 시트에만 있는 SKU
    base_wb['Sales_WMS 출고'].append(['X1', *[10 + (i % 3) for i in range(34)]])
    base_wb['0824_02 SCM FCST'].append(['X1', None, *([12] * 13)])
    base_wb['0824_01 현재고'].append(['X1', 50])
    for sheet in ('Summary_가중평균수요기준', 'Summary_실적기준', 'Summary_FCST기준'):
        base_wb[sheet].append(['X1', 1, 1.2])
    run = run_pipeline(base_wb, actual_wb, default_settings)
    x1 = next(r for r in run.results if r.inputs.sku == 'X1')
    assert not x1.inputs.in_master
    assert x1.bases['실적기준'].demand_week is not None
    assert x1.bases['실적기준'].stock_weeks is not None
    checks = check_formulas(run, default_settings)
    assert _bad(checks) == []


def _metric_idx(run, scope, basis):
    return next(i for i, m in enumerate(run.metrics) if m.scope == scope and m.basis == basis)


def test_metrics_recomputed_pass(books, default_settings):
    run = run_pipeline(*books, default_settings)
    checks = check_formulas(run, default_settings)
    assert _bad(checks) == []
    passed = {c.name for c in checks if c.status == '통과'}
    for name in ('WAPE', '편향', '결품방어율', 'SKU수'):
        assert name in passed, name


def test_tampered_wape_blocked(books, default_settings):
    run = run_pipeline(*books, default_settings)
    i = _metric_idx(run, '전체', '가중평균')
    metrics = list(run.metrics)
    metrics[i] = replace(metrics[i], wape=metrics[i].wape + 0.01)
    checks = check_formulas(replace(run, metrics=metrics), default_settings)
    assert any(c.name == 'WAPE' and c.status == '막힘' for c in checks)


def test_missing_scope_blocked(books, default_settings):
    run = run_pipeline(*books, default_settings)
    i = _metric_idx(run, '공통', '실적기준')
    metrics = [m for j, m in enumerate(run.metrics) if j != i]
    checks = check_formulas(replace(run, metrics=metrics), default_settings)
    assert any(c.layer == 1 and c.status == '막힘' and '공통' in c.target for c in checks)
