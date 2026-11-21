"""검증 하네스의 검사 결과 모델: 검사 한 건(Check)과 전체 판정(verdict)."""
from dataclasses import dataclass
from typing import Literal

Status = Literal['통과', '경고', '막힘', '검사불가']


@dataclass(frozen=True)
class Check:
    """검사 한 건. layer는 검사 층 번호, target은 검사 대상(SKU·시트 등)."""
    layer: int
    name: str
    target: str
    status: Status
    expected: str | None = None
    actual: str | None = None
    note: str | None = None


def verdict(checks: list[Check]) -> tuple[str, int]:
    """(판정, 종료 코드). 막힘이 있으면 ('막힘', 2), 경고·검사불가가 있으면 ('경고', 1), 아니면 ('통과', 0)."""
    statuses = {c.status for c in checks}
    if '막힘' in statuses:
        return '막힘', 2
    if statuses & {'경고', '검사불가'}:
        return '경고', 1
    return '통과', 0
