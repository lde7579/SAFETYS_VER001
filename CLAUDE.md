# 적정 재고일수 자동 산출 프로젝트 규칙

## 최우선 기준
- `docs/safety-stock-formulas.md`는 **수정 금지**이고 코드·엑셀·설계 문서보다 우선한다. 다르면 코드를 문서에 맞춘다. 모호하면 지적만 하고 묻는다.
- `data/`의 입력 엑셀은 원본이다. 읽기만 하고 결과는 `out/`에 쓴다(`data/`·`out/`은 git 제외).

## 실행
- 설치 `uv sync` / 테스트 `uv run pytest` (약 1분)
- 본 계산 `uv run python -m safety_stock BASE.xlsx --actual ACTUAL.xlsx -o out/결과.xlsx`
- 하네스 `uv run python -m safety_stock.harness ...` (종료 코드 0 통과, 1 경고, 2 막힘)
- 자세한 옵션은 README.

## 문서·발표
- 생성하는 모든 문서에는 생성 일시를 년월일시분(`2026-11-21 14:35`)까지 적는다.
- 발표 문구는 약자(MLOps·WAPE·ROP·LT·SKU·Grid Search·Holdout)로 쓰고 "AI 활용" 같은 표현은 쓰지 않는다. 숫자로 효과를 말한다.
- 가상 데이터(자릿수 맞춘 값 등)는 허용하되 쓴 사실을 반드시 표기한다.
- 발표 숫자는 손으로 적지 않는다: 결과 xlsx → `presentation/extract.py` → `build.js`.

## 프로젝트 스킬 (`.claude/skills/`)
- `present-refresh` 발표 재생성과 에이전트 검증
- `harness-check` 하네스 실행·판독
- `new-week` 새 주차 파일 반영
- `formula-change` 산식 관련 코드 수정 절차

## 훅 (`.claude/settings.json`)
- 산식 문서·`data/` 편집 차단, 발표 원본 수정 시 금지 문구 검사, `src/`·`tests/` 수정 후 응답 끝에 전체 테스트.
