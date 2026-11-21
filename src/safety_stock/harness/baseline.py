"""4겹: 핵심 결과 숫자를 기준값 파일로 저장하고, 이전 기준값과 비교한다."""
import hashlib
import json
import subprocess
from dataclasses import asdict
from datetime import datetime
from pathlib import Path

from safety_stock.common.xlsx import InputError
from safety_stock.harness.limits import MAX_SKU_CHANGE
from safety_stock.harness.model import Check
from safety_stock.harness.pipeline import PipelineRun, Settings
from safety_stock.inventory_days.compare import sku_verdicts
from safety_stock.purchase_master.grade import grade_verdict
from safety_stock.weight_search.search import SearchResult

_REPO = Path(__file__).resolve().parents[3]
_METRIC_FIELDS = ('n_demand', 'wape', 'bias', 'n_lt', 'coverage', 'median_actual_days')
_TOL = 0.001
_TOL_DAYS = 0.1


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def _git(*args: str) -> str | None:
    """git 호출이 실패해도 실행을 막지 않는다(실패하면 None)."""
    try:
        r = subprocess.run(['git', *args], cwd=_REPO, capture_output=True, text=True, timeout=10)
        return r.stdout.strip() if r.returncode == 0 else None
    except Exception:
        return None


def _weeks(r: range) -> str:
    return f'{r.start}-{r.stop - 1}'


def snapshot(run: PipelineRun, search: SearchResult, base_path: Path, actual_path: Path,
             settings: Settings) -> dict:
    """핵심 결과 숫자를 평탄화한 키-값으로 모은다."""
    porcelain = _git('status', '--porcelain')
    meta = {
        '저장 일시': datetime.now().strftime('%Y-%m-%d %H:%M'),
        '파일': {
            '기준': {'이름': Path(base_path).name, 'sha256': _sha256(Path(base_path))},
            '실제': {'이름': Path(actual_path).name, 'sha256': _sha256(Path(actual_path))},
        },
        '설정': {**asdict(settings.calc), '검증주차': _weeks(settings.validation_weeks),
                 '선택주차': _weeks(settings.select_weeks), '검증보류주차': _weeks(settings.holdout_weeks)},
        'git': {'커밋': _git('rev-parse', 'HEAD'),
                '작업 트리 변경': None if porcelain is None else bool(porcelain)},
    }

    v: dict = {'SKU수': len(run.results)}
    memos: dict[str, int] = {}
    for r in run.results:
        for m in r.memo:
            memos[m] = memos.get(m, 0) + 1
    for m, n in memos.items():
        v[f'점검메모/{m}'] = n
    v['재고등급일치수'] = sum(1 for sku, row in run.base.pm.items()
                        if sku in run.base.grades and grade_verdict(row, run.base.grades[sku]) == '일치')
    per_basis: dict[str, int] = {}
    for (basis, _sku), verdict in sku_verdicts(run.compare_rows).items():
        per_basis[basis] = per_basis.get(basis, 0) + (verdict == '일치')
    for basis, n in per_basis.items():
        v[f'엑셀대조일치SKU/{basis}'] = n
    for m in run.metrics:
        for f in _METRIC_FIELDS:
            v[f'검증요약/{m.scope}/{m.basis}/{f}'] = getattr(m, f)
    for c in search.choices:
        v[f'선택가중치/{c.group}'] = c.chosen
    for (span, kind), metrics in search.metrics.items():
        for m in metrics:
            v[f'가중치탐색/{span}/{kind}/{m.scope}/{m.basis}/wape'] = m.wape
    return {'meta': meta, 'values': v}


def save(path: Path, snap: dict) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(snap, ensure_ascii=False, indent=2), encoding='utf-8')


def load(path: Path) -> dict | None:
    path = Path(path)
    if not path.exists():
        return None
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
    except (ValueError, OSError) as e:
        raise InputError(f'기준값 파일을 읽을 수 없습니다: {path} ({e})') from e
    if not isinstance(data, dict) or 'meta' not in data or 'values' not in data:
        raise InputError(f'기준값 파일 형식이 맞지 않습니다: {path}')
    return data


def _differs(key: str, a, b) -> bool:
    if a is None or b is None:
        return (a is None) != (b is None)
    if isinstance(a, bool) or isinstance(b, bool) or (isinstance(a, int) and isinstance(b, int)):
        return a != b
    tol = _TOL_DAYS if key.endswith('median_actual_days') else _TOL
    return abs(a - b) > tol


def _fmt(x) -> str:
    return '없음' if x is None else str(x)


def _inputs_same(old: dict, new: dict) -> bool:
    om, nm = old.get('meta', {}), new.get('meta', {})
    files_same = all(om.get('파일', {}).get(k, {}).get('sha256') == nm.get('파일', {}).get(k, {}).get('sha256')
                     for k in ('기준', '실제'))
    return files_same and om.get('설정') == nm.get('설정')


def compare(old: dict | None, new: dict) -> list[Check]:
    if old is None:
        return [Check(4, '기준값 없음', '기준값', '경고',
                      note='이전 기준값이 없어 비교하지 못했습니다. 저장하려면 --save-baseline 옵션을 쓰세요.')]
    ov, nv = old['values'], new['values']
    out: list[Check] = []
    same_input = _inputs_same(old, new)
    if not same_input:
        out.append(Check(4, '입력 다름', '기준값', '검사불가',
                         note='입력 파일 또는 설정이 이전 기준값과 달라 값 비교를 건너뜁니다.'))
        o, n = ov.get('SKU수'), nv.get('SKU수')
        if o and n is not None:
            ratio = abs(n - o) / o
            bad = ratio > MAX_SKU_CHANGE
            out.append(Check(4, 'SKU수 급변', 'SKU수', '경고' if bad else '통과', _fmt(o), _fmt(n),
                             f'변화율 {ratio:.1%}'))
        return out

    same = 0
    for key in [*ov, *(k for k in nv if k not in ov)]:
        if key not in nv:
            out.append(Check(4, key, key, '경고', _fmt(ov[key]), None, '이번 결과에 없어진 항목'))
        elif key not in ov:
            out.append(Check(4, key, key, '경고', None, _fmt(nv[key]), '이번에 새로 생긴 항목'))
        elif _differs(key, ov[key], nv[key]):
            a, b = ov[key], nv[key]
            diff = '값 있음↔없음' if a is None or b is None else f'차이 {b - a:+g}'
            out.append(Check(4, key, key, '경고', _fmt(a), _fmt(b), diff))
        else:
            same += 1
    if not out:
        out.append(Check(4, '기준값 비교', '기준값', '통과', note=f'{same} 항목 같음'))
    return out
