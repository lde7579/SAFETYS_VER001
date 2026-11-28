"""Stop 훅: 이번 작업에서 src/·tests/ 코드를 고쳤으면 전체 테스트를 돌린다.
실패하면 Claude가 멈추지 못하게 하고 실패 내용을 알린다(같은 멈춤에서 두 번째는 막지 않고 알림만)."""
import json
import os
import subprocess
import sys
from pathlib import Path


def main():
    data = json.load(sys.stdin)
    root = Path(os.environ.get('CLAUDE_PROJECT_DIR', '.'))
    marker = root / '.claude' / '.tests-pending'
    if not marker.exists():
        return
    py = root / '.venv' / 'Scripts' / 'python.exe'
    if not py.exists():
        py = root / '.venv' / 'bin' / 'python'
    proc = subprocess.run([str(py), '-m', 'pytest', '-q', '-x', '--no-header', '-p', 'no:cacheprovider'],
                          cwd=root, capture_output=True, text=True, encoding='utf-8', errors='replace')
    tail = '\n'.join((proc.stdout + proc.stderr).strip().splitlines()[-25:])
    if proc.returncode == 0:
        marker.unlink(missing_ok=True)
        print(json.dumps({'systemMessage': '테스트 통과: ' + tail.splitlines()[-1]}, ensure_ascii=False))
    elif data.get('stop_hook_active'):
        print(json.dumps({'systemMessage': '테스트가 아직 실패합니다(자동 재시도 안 함):\n' + tail},
                         ensure_ascii=False))
    else:
        print(json.dumps({'decision': 'block',
                          'reason': '코드 수정 후 테스트가 실패했습니다. 고치거나 사용자에게 알리세요:\n' + tail},
                         ensure_ascii=False))


if __name__ == '__main__':
    main()
