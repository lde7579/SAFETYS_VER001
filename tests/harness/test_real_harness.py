"""실제 요청자 엑셀로 하네스를 돌려 보는 연동 테스트(파일이 없으면 건너뜀)."""
from pathlib import Path

import pytest

from safety_stock.common.xlsx import open_workbook
from safety_stock.harness.__main__ import main
from safety_stock.harness.formula import check_formulas
from safety_stock.harness.pipeline import Settings, clone_wb, run_pipeline
from safety_stock.harness.shake import run_shake
from safety_stock.inventory_days.calc import CalcSettings

DATA = Path(__file__).resolve().parents[2] / 'data'
BASE = DATA / '재고등급_및_안전재고_수준_점검_가중평균수요_적용_20260828_사진전사_보완.xlsx'
W43 = DATA / 'W43_가중평균수요_반영_상품_발주점검_업로드.xlsx'
W44 = DATA / 'W44_가중평균수요_반영_상품_발주점검_업로드.xlsx'

pytestmark = pytest.mark.skipif(not (BASE.exists() and W43.exists() and W44.exists()),
                                reason='실제 데이터 파일이 없음')


def _argv(actual, tmp_path, *extra):
    return [str(BASE), '--actual', str(actual), '-o', str(tmp_path / '하네스.xlsx'),
            '--baseline', str(tmp_path / '기준값.json'), *extra]


def _settings():
    return Settings(CalcSettings(), range(35, 44), range(35, 39), range(39, 44))


def test_real_w44_not_blocked_by_formula():
    base_wb, actual_wb = open_workbook(BASE), open_workbook(W44)
    run = run_pipeline(base_wb, actual_wb, _settings())
    blocked = [c for c in check_formulas(run, _settings()) if c.status == '막힘']
    assert blocked == [], [f'{c.name} {c.target}: {c.note}' for c in blocked[:5]]


def test_real_w43_default_blocked(tmp_path, capsys):
    assert main(_argv(W43, tmp_path)) == 2
    assert '검증 주차 없음' in capsys.readouterr().out


def test_real_w43_short_weeks_runs(tmp_path, capsys):
    code = main(_argv(W43, tmp_path, '--validation-weeks', '35-42', '--holdout-weeks', '39-42', '--skip-shake'))
    out = capsys.readouterr().out
    if code == 2:  # 막혔다면 1겹(산식) 때문은 아니어야 한다
        assert '1겹' not in out or '막힘' not in out.split('1겹')[1].split('\n')[0]
        pytest.fail(f'W43 짧은 구간이 막힘:\n{out}')
    assert code in (0, 1)


def test_real_shake_subset(tmp_path):
    base_wb, actual_wb = open_workbook(BASE), open_workbook(W44)
    settings = _settings()
    run = run_pipeline(base_wb, actual_wb, settings)
    checks = run_shake(clone_wb(base_wb), clone_wb(actual_wb), settings, run, tmp_path, only={1, 5, 15, 20})
    assert checks
    assert [c for c in checks if c.status != '통과'] == [], \
        [f'{c.name} {c.target} {c.status}: {c.note}' for c in checks if c.status != '통과']
