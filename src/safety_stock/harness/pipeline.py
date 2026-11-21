"""하네스가 쓰는 실행 파이프라인: 계산·대조·검증 한 번 돌리기와 통합문서 복제·탐색 실행."""
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl import Workbook

from safety_stock.inventory_days.base import BaseData, load_base
from safety_stock.inventory_days.calc import CalcSettings, SkuResult
from safety_stock.inventory_days.compare import CompareRow, compare_with_excel
from safety_stock.inventory_days.loader import load_sales
from safety_stock.inventory_days.validate import SummaryMetric, ValidationRow, summarize, validate
from safety_stock.weight_search.search import SearchResult, run_search


@dataclass(frozen=True)
class Settings:
    calc: CalcSettings
    validation_weeks: range
    select_weeks: range
    holdout_weeks: range


@dataclass(frozen=True)
class PipelineRun:
    base: BaseData
    results: list[SkuResult]
    compare_rows: list[CompareRow]
    validation: list[ValidationRow]
    metrics: list[SummaryMetric]


def run_pipeline(base_wb, actual_wb, settings: Settings) -> PipelineRun:
    """report.run과 같은 순서로 계산·대조·검증한다. 입력 오류(InputError)는 그대로 올린다."""
    base = load_base(base_wb)
    results = base.results(settings.calc)
    compare_rows = compare_with_excel(results, base.summaries)
    validation = validate(results, load_sales(actual_wb), settings.validation_weeks)
    return PipelineRun(base, results, compare_rows, validation, summarize(validation))


def clone_wb(wb) -> Workbook:
    """통합문서를 메모리에서 저장했다 다시 열어 독립된 사본(값만, data_only)을 만든다."""
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return openpyxl.load_workbook(buf, data_only=True)


def run_search_wb(base_wb, actual_wb, settings: Settings, tmp_dir: Path) -> SearchResult:
    """두 통합문서를 tmp_dir에 저장하고 가중치 탐색을 돌린다(전체 구간 = 선택 시작 ~ 검증 끝)."""
    tmp_dir = Path(tmp_dir)
    base_path, actual_path = tmp_dir / 'base.xlsx', tmp_dir / 'actual.xlsx'
    base_wb.save(base_path)
    actual_wb.save(actual_path)
    full = range(settings.select_weeks.start, settings.holdout_weeks.stop)
    return run_search(base_path, actual_path, settings.calc, settings.select_weeks,
                      settings.holdout_weeks, full)
