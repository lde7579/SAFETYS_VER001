"""명령줄 진입점: python -m safety_stock.harness BASE.xlsx --actual ACTUAL.xlsx -o OUT.xlsx"""
import argparse
import sys
import tempfile
from pathlib import Path

from safety_stock.__main__ import _check_args
from safety_stock.common.xlsx import InputError, open_workbook, parse_weeks
from safety_stock.harness import baseline
from safety_stock.harness.formula import check_formulas
from safety_stock.harness.model import Check, verdict
from safety_stock.harness.pipeline import Settings, run_pipeline, run_search_wb
from safety_stock.harness.report import SKIPPED_SHAKE, console_summary, write_report
from safety_stock.harness.sanity import check_inputs, check_results
from safety_stock.harness.shake import run_shake
from safety_stock.inventory_days.calc import CalcSettings

DEFAULT_BASELINE = Path('data/하네스_기준값.json')


def _weeks_label(r: range) -> str:
    return f'WK{r.start:02d}~WK{r.stop - 1:02d}'


def _parse(argv) -> argparse.Namespace:
    p = argparse.ArgumentParser(prog='safety_stock.harness', description='검증 하네스: 계산 결과의 네 겹 검증')
    p.add_argument('base', type=Path, help='요청자 기준 엑셀')
    p.add_argument('--actual', type=Path, required=True, help='실제 출고 엑셀(사후 검증용)')
    p.add_argument('-o', '--out', type=Path, required=True, help='하네스 보고서 xlsx 경로')
    p.add_argument('--actual-last-week', type=int, default=31, help='실적 마지막 주차(기본 31)')
    p.add_argument('--fcst-weeks', type=int, default=13, help='FCST 사용 주 수(기본 13)')
    p.add_argument('--validation-weeks', default='35-43', help='검증 주차 A-B(기본 35-43)')
    p.add_argument('--select-weeks', default='35-38', help='가중치 선택 구간 A-B(기본 35-38)')
    p.add_argument('--holdout-weeks', default='39-43', help='가중치 검증 구간 A-B(기본 39-43)')
    p.add_argument('--baseline', type=Path, default=DEFAULT_BASELINE, help=f'기준값 파일(기본 {DEFAULT_BASELINE})')
    p.add_argument('--save-baseline', action='store_true', help='이번 결과를 기준값으로 저장(막힘이면 저장 안 함)')
    p.add_argument('--skip-shake', action='store_true', help='3겹(흔들기)을 건너뜀')
    return p.parse_args(argv)


def _settings(args) -> tuple[Settings | None, str | None]:
    """명령줄 값을 검사해 (설정, 오류 메시지)를 돌려준다."""
    weeks, error = _check_args(args)  # 본 계산과 같은 규칙
    if error:
        return None, error
    select, holdout = parse_weeks(args.select_weeks), parse_weeks(args.holdout_weeks)
    if select is None:
        return None, f"--select-weeks 형식이 잘못되었습니다: '{args.select_weeks}' (예: 35-38, 앞 주차 ≤ 뒤 주차)"
    if holdout is None:
        return None, f"--holdout-weeks 형식이 잘못되었습니다: '{args.holdout_weeks}' (예: 39-43, 앞 주차 ≤ 뒤 주차)"
    if holdout.start < select.stop:  # weight_search CLI와 같은 규칙
        return None, (f'--holdout-weeks({args.holdout_weeks})는 --select-weeks({args.select_weeks}) 뒤여야 합니다'
                      '(겹치면 선택 데이터가 검증에 섞임)')
    if select.start <= args.actual_last_week:
        return None, (f'--select-weeks 시작({select.start})은 --actual-last-week({args.actual_last_week})보다 '
                      '뒤여야 합니다(선택 구간 실제 출고가 계산 입력에 섞임)')
    calc = CalcSettings(actual_last_week=args.actual_last_week, fcst_weeks=args.fcst_weeks)
    return Settings(calc, weeks, select, holdout), None


def _meta(args, settings: Settings) -> dict[str, str]:
    porcelain = baseline._git('status', '--porcelain')
    git = '알 수 없음' if porcelain is None else ('작업 트리 변경 있음' if porcelain else '작업 트리 깨끗함')
    commit = baseline._git('rev-parse', '--short', 'HEAD') or '알 수 없음'
    c = settings.calc
    return {
        '기준 파일': args.base.name,
        '실제 출고 파일': args.actual.name,
        '설정': (f'실적 마지막 주차 {c.actual_last_week} · FCST {c.fcst_weeks}주 · 검증 {_weeks_label(settings.validation_weeks)}'
                 f' · 선택 {_weeks_label(settings.select_weeks)} · 검증보류 {_weeks_label(settings.holdout_weeks)}'),
        '기준값 파일': str(args.baseline),
        'git': f'커밋 {commit} · {git}',
    }


def _guard(layer: int, checks: list[Check], fn, *a):
    """단계 하나를 돌린다. 예상 밖 예외는 '하네스 실행 오류' 막힘 한 줄로 바꿔 checks에 더하고 None을 돌려준다.
    InputError는 호출한 쪽이 입력 오류로 다루도록 그대로 올린다."""
    try:
        return fn(*a)
    except InputError:
        raise
    except Exception as e:  # noqa: BLE001 - 한 단계의 사고가 판정·보고서를 막지 않게
        checks.append(Check(layer, '하네스 실행 오류', '-', '막힘', note=f'{type(e).__name__}: {e}'))
        return None


def _run_checks(args, settings: Settings, base_wb, actual_wb) -> tuple[list[Check], dict | None]:
    """겹별 검사를 돌려 (검사 목록, 이번 기준값 스냅샷 또는 None)을 돌려준다."""
    checks: list[Check] = []
    inputs = _guard(2, checks, check_inputs, base_wb, actual_wb, settings)
    if inputs is None or any(c.status == '막힘' for c in inputs):  # 입력이 막혔으면 계산을 건너뛴다
        return checks + (inputs or []), None
    checks += inputs
    try:
        run = run_pipeline(base_wb, actual_wb, settings)
    except InputError as e:
        return [*checks, Check(1, '파이프라인 실행', '-', '막힘', note=str(e))], None
    except Exception as e:  # noqa: BLE001
        return [*checks, Check(1, '하네스 실행 오류', '-', '막힘', note=f'{type(e).__name__}: {e}')], None
    checks += _guard(1, checks, check_formulas, run, settings) or []
    checks += _guard(2, checks, check_results, run) or []
    search = None
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        (tmp / 'search').mkdir()
        try:
            search = run_search_wb(base_wb, actual_wb, settings, tmp / 'search')
        except InputError as e:
            return [*checks, Check(4, '가중치 탐색 실행', '-', '막힘', note=str(e))], None
        except Exception as e:  # noqa: BLE001
            checks.append(Check(4, '하네스 실행 오류', '가중치 탐색', '막힘', note=f'{type(e).__name__}: {e}'))
        if args.skip_shake:
            checks.append(Check(3, SKIPPED_SHAKE, '3겹', '검사불가', note='--skip-shake로 흔들기 검사를 건너뛰었습니다.'))
        else:
            (tmp / 'shake').mkdir()
            checks += _guard(3, checks, run_shake, base_wb, actual_wb, settings, run, tmp / 'shake') or []
    snap = _guard(4, checks, baseline.snapshot, run, search, args.base, args.actual, settings) if search else None
    return checks, snap


def _run(argv) -> int:
    args = _parse(argv)
    settings, error = _settings(args)
    if error:
        print(f'입력 오류: {error}')
        return 2
    try:
        for dest, name in ((args.out, '결과 파일'), (args.baseline, '기준값 파일')):
            for src in (args.base, args.actual):
                if dest.resolve() == src.resolve():
                    raise InputError(f'{name} 경로가 입력 파일과 같습니다: {dest}')
        if args.out.resolve() == args.baseline.resolve():
            raise InputError(f'결과 파일과 기준값 파일 경로가 같습니다: {args.out}')
        old = baseline.load(args.baseline)
        base_wb, actual_wb = open_workbook(args.base), open_workbook(args.actual)
        checks, snap = _run_checks(args, settings, base_wb, actual_wb)
    except InputError as e:
        print(f'입력 오류: {e}')
        return 2

    if snap is not None:
        checks += _guard(4, checks, baseline.compare, old, snap) or []
    result = verdict(checks)

    notes = []
    if args.save_baseline:
        if snap is None or result[0] == '막힘':
            notes.append('막힘이라 기준값을 저장하지 않았습니다.')
        else:
            baseline.save(args.baseline, snap)
            notes.append(f'기준값을 저장했습니다: {args.baseline}')
    try:
        write_report(args.out, checks, result, _meta(args, settings))
        out = args.out
    except Exception as e:  # 보고서를 못 써도 판정은 알려준다
        notes.append(f'보고서를 쓰지 못했습니다: {e}')
        out = None
    print(console_summary(checks, result, out))
    for n in notes:
        print(n)
    return result[1]


def main(argv: list[str] | None = None) -> int:
    try:
        return _run(argv)
    except SystemExit:  # argparse의 --help·인자 오류는 그대로 낸다
        raise
    except Exception as e:  # noqa: BLE001 - 마지막 방어선: 어떤 사고도 종료 코드 2(막힘)로
        print(f'하네스 실행 오류: {type(e).__name__}: {e}')
        return 2


if __name__ == '__main__':
    sys.exit(main())
