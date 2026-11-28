"""PostToolUse 훅: 발표자료 원본을 고친 뒤 금지 표현("AI 활용" 등)이 있으면 Claude에게 되돌려 알린다."""
import json
import re
import sys
from pathlib import Path

TARGETS = ('presentation/build.js', 'presentation/extract.py')
BANNED = re.compile(r'(?<![A-Za-z])AI(?![A-Za-z])|생성형|인공지능')


def main():
    data = json.load(sys.stdin)
    path = (data.get('tool_input') or {}).get('file_path') or ''
    norm = path.replace(chr(92), '/')
    if not norm.endswith(TARGETS):
        return
    hits = []
    for no, line in enumerate(Path(path).read_text(encoding='utf-8').splitlines(), 1):
        if BANNED.search(line):
            hits.append(f'{no}행: {line.strip()[:80]}')
    if hits:
        print(json.dumps({
            'decision': 'block',
            'reason': '발표 문구 방침 위반(AI 활용 같은 표현 금지, MLOps·WAPE·Grid Search 같은 약자로 쓰기): '
                      + ' / '.join(hits[:10]),
        }, ensure_ascii=False))


if __name__ == '__main__':
    main()
