import re

import openpyxl
import pytest

from safety_stock.harness.__main__ import main
from safety_stock.harness.model import Check
from safety_stock.harness.report import console_summary, write_report


@pytest.fixture
def files(books, tmp_path):
    base, actual = books
    b, a = tmp_path / 'base.xlsx', tmp_path / 'actual.xlsx'
    base.save(b)
    actual.save(a)
    return b, a, tmp_path


def _argv(files, *extra, shake=False):
    b, a, d = files
    argv = [str(b), '--actual', str(a), '-o', str(d / 'out.xlsx'), '--actual-last-week', '34',
            '--baseline', str(d / 'base.json'), *extra]
    return argv if shake else [*argv, '--skip-shake']


def test_cli_clean_run_warns_without_baseline(files, capsys):
    assert main(_argv(files)) == 1
    out = capsys.readouterr().out
    assert '[4겹 비교]' in out and '기준값 없음' in out
    assert '[3겹 흔들기] 건너뜀' in out
    assert re.search(r'판정: 경고 \(종료 코드 1\)', out)


def test_cli_save_then_pass(files, capsys):
    main(_argv(files, '--save-baseline'))
    assert (files[2] / 'base.json').exists()
    assert main(_argv(files, '--save-baseline')) == 1  # --skip-shake라 경고
    capsys.readouterr()
    assert main(_argv(files, shake=True)) == 0
    assert '판정: 통과' in capsys.readouterr().out


def test_cli_blocked_no_save(files, capsys):
    b, a, d = files
    wb = openpyxl.load_workbook(a)
    ws = wb['출고실적']
    col = next(c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value == 'WK43')
    ws.delete_cols(col)
    wb.save(a)
    assert main(_argv(files, '--save-baseline')) == 2
    out = capsys.readouterr().out
    assert '막힘이라 기준값을 저장하지 않았습니다' in out
    assert not (d / 'base.json').exists()


@pytest.mark.parametrize('extra', [['--validation-weeks', '43-35'], ['--fcst-weeks', '0'],
                                   ['--select-weeks', 'x'], ['--holdout-weeks', '9'],
                                   ['--select-weeks', '30-34'], ['--holdout-weeks', '38-43']])
def test_cli_bad_weeks_exit_2(files, capsys, extra):
    assert main(_argv(files, *extra)) == 2
    assert '입력 오류' in capsys.readouterr().out


def test_cli_missing_file_exit_2(files, capsys):
    b, a, d = files
    assert main([str(d / 'nope.xlsx'), '--actual', str(a), '-o', str(d / 'o.xlsx')]) == 2
    assert '입력 오류' in capsys.readouterr().out


def test_report_sheets_and_timestamp(tmp_path):
    checks = [Check(1, '산식', 'F1', '통과'), Check(2, '범위', 'F2', '경고', '1', '2', '메모'),
              Check(3, '흔들기', '1번', '막힘'), Check(4, '기준값 없음', '기준값', '검사불가')]
    path = tmp_path / 'r.xlsx'
    write_report(path, checks, ('막힘', 2), {'기준 파일': 'base.xlsx'})
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames == ['요약', '1겹_산식', '2겹_범위', '3겹_흔들기', '4겹_비교', '적용기준']
    text = ' '.join(str(c.value) for row in wb['적용기준'].iter_rows() for c in row)
    assert re.search(r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}', text)
    assert wb['2겹_범위']['A1'].value == '상태'
    assert wb['2겹_범위'].freeze_panes == 'A2'


def test_console_summary_status_priority():
    checks = [Check(1, 'a', 't', '통과'), Check(2, 'b', 't', '경고', note='n1'),
              Check(2, 'c', 't', '막힘', note='n2'), Check(3, '건너뜀', '3겹', '검사불가')]
    s = console_summary(checks, ('막힘', 2), None)
    assert '[1겹 산식]' in s and '[2겹 범위]   막힘' in s and '[3겹 흔들기] 건너뜀' in s
    assert s.splitlines()[-1].startswith('판정: 막힘 (종료 코드 2)')


def test_skip_shake_is_warning(files, capsys):
    main(_argv(files))
    wb = openpyxl.load_workbook(files[2] / 'out.xlsx')
    rows = [[c.value for c in r] for r in wb['3겹_흔들기'].iter_rows(min_row=2)]
    assert any('검사불가' in r and '건너뜀' in r[1] for r in rows)


def test_cli_stage_exception_becomes_blocked(files, capsys, monkeypatch):
    from safety_stock.harness import __main__ as cli

    def boom(run):
        raise RuntimeError('일부러')

    monkeypatch.setattr(cli, 'check_results', boom)
    assert main(_argv(files)) == 2
    out = capsys.readouterr().out
    assert '하네스 실행 오류' in out and 'RuntimeError' in out and '판정: 막힘' in out
    assert (files[2] / 'out.xlsx').exists()


def test_cli_last_resort_guard(files, capsys, monkeypatch):
    from safety_stock.harness import __main__ as cli

    def boom(*a, **k):
        raise RuntimeError('일부러')

    monkeypatch.setattr(cli, 'verdict', boom)
    assert main(_argv(files)) == 2
    assert '하네스 실행 오류' in capsys.readouterr().out


def test_cli_out_equals_baseline_exit_2(files, capsys):
    b, a, d = files
    argv = [str(b), '--actual', str(a), '-o', str(d / 'same.json'), '--baseline', str(d / 'same.json'),
            '--skip-shake']
    assert main(argv) == 2
    assert '입력 오류' in capsys.readouterr().out


def test_console_shows_blocked_and_warning_counts():
    checks = [Check(2, 'b', 't', '경고'), Check(2, 'c', 't', '막힘'), Check(2, 'd', 't', '막힘')]
    assert '막힘 2 · 경고 1' in console_summary(checks, ('막힘', 2), None)
