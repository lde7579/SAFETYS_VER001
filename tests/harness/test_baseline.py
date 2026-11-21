import copy

import pytest

from safety_stock.common.xlsx import InputError
from safety_stock.harness import baseline
from safety_stock.harness.pipeline import run_pipeline, run_search_wb


@pytest.fixture
def snap(books, default_settings, tmp_path):
    base, actual = books
    bp, ap = tmp_path / 'base.xlsx', tmp_path / 'actual.xlsx'
    base.save(bp)
    actual.save(ap)
    (tmp_path / 'tmp').mkdir()
    run = run_pipeline(base, actual, default_settings)
    search = run_search_wb(base, actual, default_settings, tmp_path / 'tmp')
    return baseline.snapshot(run, search, bp, ap, default_settings)


def _fresh(snap):
    return copy.deepcopy(snap)


def test_snapshot_contents(snap):
    v = snap['values']
    assert v['SKU수'] == 6
    assert '재고등급일치수' in v
    assert any(k.startswith('검증요약/') and k.endswith('/wape') for k in v)
    assert any(k.startswith('선택가중치/') for k in v)
    assert any(k.startswith('가중치탐색/') for k in v)
    assert any(k.startswith('엑셀대조일치SKU/') for k in v)
    m = snap['meta']
    assert m['설정']['검증주차'] == '35-43'
    assert len(m['파일']['기준']['sha256']) == 64


def test_snapshot_roundtrip(snap, tmp_path):
    p = tmp_path / '하위' / 'b.json'
    baseline.save(p, snap)
    assert baseline.load(p) == snap


def test_same_snapshot_passes(snap):
    out = baseline.compare(_fresh(snap), _fresh(snap))
    assert len(out) == 1 and out[0].status == '통과' and out[0].layer == 4
    assert out[0].name == '기준값 비교' and '항목 같음' in out[0].note


def _first_key(snap, suffix):
    return next(k for k in snap['values'] if k.endswith(suffix) and snap['values'][k] is not None)


def test_changed_wape_warns(snap):
    k = _first_key(snap, '/wape')
    new = _fresh(snap)
    new['values'][k] += 0.002
    out = baseline.compare(snap, new)
    assert [c.name for c in out if c.status == '경고'] == [k]
    new2 = _fresh(snap)
    new2['values'][k] += 0.0005
    assert all(c.status == '통과' for c in baseline.compare(snap, new2))


def test_days_tolerance(snap):
    k = _first_key(snap, 'median_actual_days')
    new = _fresh(snap)
    new['values'][k] += 0.05
    assert all(c.status == '통과' for c in baseline.compare(snap, new))
    new['values'][k] += 0.1
    assert [c.name for c in baseline.compare(snap, new) if c.status == '경고'] == [k]


def test_none_vs_value_and_missing_keys(snap):
    k = _first_key(snap, '/wape')
    new = _fresh(snap)
    new['values'][k] = None
    new['values']['새키'] = 1
    del new['values']['SKU수']
    names = {c.name for c in baseline.compare(snap, new) if c.status == '경고'}
    assert names == {k, '새키', 'SKU수'}


def test_missing_baseline_warns(snap):
    out = baseline.compare(None, snap)
    assert len(out) == 1 and out[0].name == '기준값 없음' and out[0].status == '경고'
    assert '--save-baseline' in out[0].note


def test_inputs_differ_still_checks_sku_count(snap):
    old, new = _fresh(snap), _fresh(snap)
    old['values']['SKU수'] = 100
    new['values']['SKU수'] = 115
    new['meta']['파일']['기준']['sha256'] = 'x' * 64
    out = baseline.compare(old, new)
    assert [c.status for c in out if c.name == '입력 다름'] == ['검사불가']
    assert [c.status for c in out if c.name == 'SKU수 급변'] == ['경고']
    assert len(out) == 2
    new['values']['SKU수'] = 105
    assert [c.status for c in baseline.compare(old, new) if c.name == 'SKU수 급변'] == ['통과']


def test_broken_json_input_error(tmp_path):
    p = tmp_path / 'b.json'
    p.write_text('{깨짐', encoding='utf-8')
    with pytest.raises(InputError):
        baseline.load(p)
    assert baseline.load(tmp_path / '없음.json') is None
