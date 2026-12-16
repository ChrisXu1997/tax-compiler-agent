"""Identify financial statements that do not supply the compiler's input fields."""

from collections.abc import Iterable

from .periods import clean
from .schema import ReportTypeNotFound

TITLE_ROWS = 8
CONSOLIDATED_PROFIT = "合并利润表"
REPORT_MARKERS = {
    "资产负债表": (("流动资产", "资产总计"), ("流动负债", "负债合计")),
    "现金流量表": (("经营活动产生的现金流量", "经营活动现金流量"),
              ("投资活动产生的现金流量", "筹资活动产生的现金流量", "销售商品、提供劳务收到的现金")),
}


class AuxiliaryFinancialReports(ReportTypeNotFound):
    def __init__(self, filename: str, kinds: Iterable[str]) -> None:
        self.kinds = tuple(sorted(set(kinds)))
        super().__init__(f"{filename} 是辅助财务报表。请上传申报主体的科目余额表或利润表（单体）。")


def auxiliary_financial_type(rows: Iterable[Iterable[object]]) -> str | None:
    grid = [tuple("".join(clean(value).split()) for value in row) for row in rows]
    headings = {
        cell.strip("《》").removeprefix("合并").removeprefix("母公司").removeprefix("小企业")
        for row in grid[:TITLE_ROWS] for cell in row if cell
    }
    kinds = headings & REPORT_MARKERS.keys()
    if len(kinds) != 1 or any(
        title in heading for heading in headings for title in ("申报表", "科目余额表", "利润表", "损益表")
    ):
        return None
    kind = next(iter(kinds))
    body = "\n".join(cell for row in grid for cell in row if cell)
    if "借方" in body and "贷方" in body:
        return None
    if all(any(marker in body for marker in group) for group in REPORT_MARKERS[kind]):
        return kind
    return None
