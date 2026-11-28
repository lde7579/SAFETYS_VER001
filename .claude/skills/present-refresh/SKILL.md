---
name: present-refresh
description: 발표자료(PPT)를 결과 xlsx에서 다시 만들고 장별 그림으로 검증할 때 사용. "발표 갱신", "PPT 다시 만들어", "발표자료 업데이트", 발표 숫자·문구 수정 후 재생성 요청에 쓴다.
---

# 발표자료 갱신

발표 숫자는 손으로 적지 않는다. 결과 xlsx → `data.json` → PPT 순서로만 만든다.

## 순서 (저장소 루트에서)

기준 파일은 `data/`의 보완본(`재고등급_..._보완.xlsx`), 실제 출고는 가장 최근 주차 업로드 파일(지금은 W44)이다. 가상 보완본(`_가상보완.xlsx`)은 쓰지 않는다.

```
uv run python -m safety_stock data/<보완본>.xlsx --actual data/<W44 업로드>.xlsx -o out/결과_산출검증.xlsx
uv run python -m safety_stock.weight_search data/<보완본>.xlsx --actual data/<W44 업로드>.xlsx -o out/가중치탐색.xlsx
uv run python presentation/extract.py
node presentation/build.js
powershell -ExecutionPolicy Bypass -File presentation/render.ps1
```

- `node_modules`가 없으면 먼저 `presentation` 폴더에서 `npm install`.
- `render.ps1`은 PowerPoint가 설치된 PC에서만 된다. 실패하면 그 사실을 알리고 그림 검증은 건너뛰었다고 보고한다.
- 한 단계라도 실패하면 멈추고 원문 오류를 보여 준다. 다음 단계로 넘어가지 않는다.

## 검증 (필수: 다른 에이전트에게 맡긴다)

사용자 요청: "생성한 ppt는 다시 세션의 에이전트로 검증". 내가 만든 것을 내가 확인하지 않는다.
`out/render/slide-NN.png`와 `presentation/data.json` 경로를 주고 새 에이전트에게 아래를 점검시킨다.

1. 장마다 숫자가 `data.json`과 같은지(반올림 자릿수 포함)
2. 글자 넘침·겹침·잘림
3. 생성 일시가 **년월일시분**(`2026-11-21 14:35` 형식)까지 있는지
4. 문구: 약자(MLOps·WAPE·ROP·LT·SKU·Grid Search·Holdout)를 쓰고 "AI 활용/AI 탐색/AI 기반/생성형 AI" 같은 표현이 없는지
5. 가상 데이터(예: 자릿수 맞춘 SKU 코드)를 썼다면 그 사실이 장에 적혀 있는지
6. 한계(개선이 몰린 그룹, 결품 방어율 하락, 입력 일부 역산)가 빠지지 않았는지

지적이 나오면 `build.js` 또는 `extract.py`를 고친 뒤 생성과 검증을 다시 한다.

## 보고

결과 경로(`out/발표_적정재고일수.pptx`), 장 수, 검증 지적과 처리 내역을 한국어로 짧게 보고한다.
