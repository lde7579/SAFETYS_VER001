"""하네스 결과 출력: 콘솔 요약과 xlsx 보고서. 쓰기는 이 모듈에서만 한다."""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from safety_stock.harness import limits
from safety_stock.harness.model import Check

LAYER_NAMES = {1: '산식', 2: '범위', 3: '흔들기', 4: '비교'}
LAYER_SHEETS = {1: '1겹_산식', 2: '2겹_범위', 3: '3겹_흔들기', 4: '4겹_비교'}
REPORT_SHEETS = ['요약', *LAYER_SHEETS.values(), '적용기준']
SKIPPED_SHAKE = '건너뜀'  # --skip-shake일 때 3겹에 넣는 검사불가 한 줄의 이름
_ORDER = {'막힘': 0, '경고': 1, '검사불가': 2, '통과': 3}
_HEADERS = ['상태', '검사', '대상', '기대', '실제', '설명']


def _label(layer: int) -> str:
    # 글자 폭을 맞추기 위해 3겹만 공백 한 칸
    return f'[{layer}겹 {LAYER_NAMES[layer]}]' + (' ' if layer == 3 else '   ')


def _count(checks: list[Check], status: str) -> int:
    return sum(1 for c in checks if c.status == status)


def _layer_text(layer: int, checks: list[Check]) -> str:
    mine = [c for c in checks if c.layer == layer]
    if not mine:
        return '실행 안 함'
    if layer == 3 and any(c.name == SKIPPED_SHAKE for c in mine):
        return '건너뜀'
    blocked, warned, unable = (_count(mine, s) for s in ('막힘', '경고', '검사불가'))
    if blocked:
        head = f'막힘 {blocked}' + (f' · 경고 {warned}' if warned else '')
    elif warned:
        head = f'경고 {warned}'
    elif unable:
        head = f'검사불가 {unable}'
    else:
        return f'통과   {len(mine)}건'
    shown = sorted((c for c in mine if c.status != '통과'), key=lambda c: _ORDER[c.status])[:3]
    detail = ' · '.join(f'{c.name}({c.target})' + (f' {c.note}' if c.note else '') for c in shown)
    return f'{head}  {detail}'


def console_summary(checks: list[Check], verdict: tuple[str, int], out: Path | None) -> str:
    lines = [_label(n) + _layer_text(n, checks) for n in LAYER_NAMES]
    where = f' · 보고서 {out}' if out else ''
    lines.append(f'판정: {verdict[0]} (종료 코드 {verdict[1]}){where}')
    return '\n'.join(lines)


def _sheet(ws, headers: list[str], rows: list[list]) -> None:
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h).font = Font(bold=True)
    for r, row in enumerate(rows, start=2):
        for c, v in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=v)
    for c, h in enumerate(headers, start=1):
        width = max([len(str(h)), *(len(str(row[c - 1])) for row in rows if row[c - 1] is not None)])
        ws.column_dimensions[get_column_letter(c)].width = min(max(width + 2, 8), 60)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{max(len(rows) + 1, 2)}'


def _limits() -> list[list]:
    names = {'MAX_TARGET_DAYS': '적정재고일수 상한(일)', 'MAX_WAPE': 'WAPE 상한', 'MIN_COVERAGE': '결품방어율 하한',
             'MAX_EXCLUDED_RATIO': '채점 제외 비율 상한', 'MAX_SKU_CHANGE': 'SKU 변화 비율 상한'}
    return [[f'경계값 {k}', f'{getattr(limits, k)} ({label})'] for k, label in names.items()]


def write_report(path: Path, checks: list[Check], verdict: tuple[str, int], meta: dict[str, str]) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)

    summary = []
    for n, name in LAYER_NAMES.items():
        mine = [c for c in checks if c.layer == n]
        summary.append([f'{n}겹 {name}', len(mine), *(_count(mine, s) for s in ('통과', '경고', '막힘', '검사불가')),
                        _layer_text(n, checks)])
    summary.append(['판정', len(checks), *(_count(checks, s) for s in ('통과', '경고', '막힘', '검사불가')),
                    f'{verdict[0]} (종료 코드 {verdict[1]})'])
    _sheet(wb.create_sheet('요약'), ['겹', '검사 수', '통과', '경고', '막힘', '검사불가', '요약'], summary)

    for n, sheet in LAYER_SHEETS.items():
        mine = sorted((c for c in checks if c.layer == n), key=lambda c: _ORDER[c.status])  # 안정 정렬
        _sheet(wb.create_sheet(sheet), _HEADERS,
               [[c.status, c.name, c.target, c.expected, c.actual, c.note] for c in mine])

    # 생성 일시는 년월일시분까지 표기한다
    basis = [['생성 일시', datetime.now().strftime('%Y-%m-%d %H:%M')], *([k, v] for k, v in meta.items()),
             *_limits()]
    _sheet(wb.create_sheet('적용기준'), ['항목', '내용'], basis)
    wb.save(path)
