"""2겹(상식 범위) 경계값 모음. 이 값을 넘으면 경고 또는 막힘으로 본다."""

MAX_TARGET_DAYS = 365      # 적정재고일수 상한(일)
MAX_WAPE = 1.0             # WAPE 상한(100%)
MIN_COVERAGE = 0.5         # 결품방어율 하한
MAX_EXCLUDED_RATIO = 0.5   # 채점 제외 비율 상한
MAX_SKU_CHANGE = 0.1       # 3겹/4겹에서 쓰는 SKU 변화 비율 상한
