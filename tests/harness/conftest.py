import pytest

from safety_stock.harness.pipeline import Settings
from safety_stock.inventory_days.calc import CalcSettings

# 튜플 순서: SKU, 그룹, 품목명, 재고등급, 실적w, FCSTw, 리드타임(일), 안전재고 값, 구매단가, 기초재고, 기말재고,
# FCST, 리드타임등급, 품질등급, 출고 기준 수량(SKU마다 달라 등급·결과가 갈린다)
_SKUS = [
    ('F1', 'FLT', '필터1', 'A', 0.7, 0.3, 7, 20, 5000, 100, 100, 100, 'A', 'A', 40),
    ('F2', 'FLT', '필터2', 'B', 0.7, 0.3, 14, 30, 2500, 200, 150, 80, 'B', 'A', 25),
    ('F3', 'FLT', '필터3', 'B', 0.5, 0.5, 21, 40, 1200, 150, 120, 60, 'B', 'B', 15),
    ('F4', 'FLT', '필터4', 'C', 0.3, 0.7, 28, 50, 500, 300, 280, 30, 'C', 'C', 6),
    ('M1', 'MAT', '소재1', 'A', 0.7, 0.3, 10, 25, 3200, 120, 90, 90, 'A', 'B', 30),
    ('M2', 'MAT', '소재2', 'C', 0.5, 0.5, 30, 45, 800, 250, 230, 20, 'C', 'C', 8),
]


@pytest.fixture
def books(make_wb):
    """(기준 통합문서, 실제 출고 통합문서). 저장하지 않고 객체로 돌려준다.

    출고 WK01~WK34, 실제 출고 WK35~WK43, SKU 6개(FLT 4·MAT 2).
    """
    weeks = [f'WK{n:02d}' for n in range(1, 35)]
    fcst_labels = [f'W{n}(08/24)' for n in range(35, 48)]
    summary_head = ['SKU', '평균수요', '과소예측보정계수']
    head = ['SKU', '품목그룹', '품목명', '재고등급', '실적 가중치', 'FCST 가중치', '리드타임(일)', '안전재고 값',
            '구매단가', '기초재고', '기말재고', 'FCST', '리드타임', '품질이슈', '리드타임', '품질이슈',
            '회전율', '단가', '회전율', '회전율', '단가']
    pm_rows = [head] + [[*s[:14], 3, 3] for s in _SKUS]
    sales = [['SKU', *weeks]] + [[s[0], *[s[14] + (i % 5) for i in range(34)]] for s in _SKUS]
    fcst = [['품목 ID', 'x', *fcst_labels]] + [[s[0], None, *([s[14]] * 13)] for s in _SKUS]
    onhand = [['품목 ID', '현재고']] + [[s[0], s[9]] for s in _SKUS]
    summary = [summary_head] + [[s[0], 1, 1.2] for s in _SKUS]
    base = make_wb({
        'W30 구매마스터': pm_rows,
        'Sales_WMS 출고': sales,
        '0824_02 SCM FCST': fcst,
        '0824_01 현재고': onhand,
        'Summary_가중평균수요기준': summary,
        'Summary_실적기준': summary,
        'Summary_FCST기준': summary,
    })
    actual = make_wb({'출고실적': [['SKU', *[f'WK{n}' for n in range(35, 44)]]]
                      + [[s[0], *[s[14] + i % 3 for i in range(9)]] for s in _SKUS]})
    return base, actual


@pytest.fixture
def default_settings():
    return Settings(calc=CalcSettings(actual_first_week=1, actual_last_week=34, fcst_weeks=13),
                    validation_weeks=range(35, 44), select_weeks=range(35, 39),
                    holdout_weeks=range(39, 44))
