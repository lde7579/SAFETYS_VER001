"""PostToolUse 훅: src/ 또는 tests/의 .py를 고치면 '테스트 필요' 표시 파일을 만든다(Stop 훅이 읽음)."""
import json
import os
import sys
from pathlib import Path


def main():
    data = json.load(sys.stdin)
    path = (data.get('tool_input') or {}).get('file_path') or ''
    root = Path(os.environ.get('CLAUDE_PROJECT_DIR') or data.get('cwd') or '.').resolve()
    try:
        rel = Path(path).resolve().relative_to(root).as_posix()
    except ValueError:
        return
    if rel.endswith('.py') and rel.startswith(('src/', 'tests/')):
        (root / '.claude' / '.tests-pending').write_text(rel, encoding='utf-8')


if __name__ == '__main__':
    main()
