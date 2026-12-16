"""Extract digital tax forms without guessing missing amounts."""

from contextlib import contextmanager
from dataclasses import dataclass, replace
from io import BytesIO
from pathlib import Path
import re

import pdfplumber
from pdfplumber.page import Page
from pdfplumber.utils.exceptions import PdfminerException
from pdfminer.pdfdocument import PDFEncryptionError, PDFPasswordIncorrect
from pdfminer.pdfexceptions import PDFException
from pdfminer.psparser import PSEOF

from .auxiliary_reports import CONSOLIDATED_PROFIT, AuxiliaryFinancialReports, auxiliary_financial_type
from .excel_import import read_ledger_grid
from .official_forms import (
    STAMP_BASE_HEADERS, STAMP_DUE_HEADERS, STAMP_MAIN_TITLE, STAMP_TITLE, STAMP_TOPIC_HEADERS,
    VAT_APPENDIX_HEADER_OUTPUT, VAT_APPENDIX_HEADER_SALES, VAT_MAIN_TITLE, VAT_SALES_TITLE, VAT_SMALL_TITLE,
    _context, _label, _row_code, read_official,
)
from .periods import clean, period_labels, row_period
from .profit_import import consolidated_profit, profit_table, read_profit
from .schema import (
    DRAFT_NOTICE, STAMP_MAIN, STAMP_SOURCE, VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED, VAT_SALES_LEGACY, VAT_SMALL_LEGACY,
    ReportTypeNotFound,
)
from .unified_vat import (
    BUSINESS_INFO_TITLE, GENERAL_CURRENT, INPUT_APPENDIX_CAPTION, INPUT_APPENDIX_CELLS, INPUT_APPENDIX_TITLE,
    UNIFIED_TITLE, read_unified_main, unified_appendix, workbook_metadata,
)
from .taxpayer import header_taxpayer, same_taxpayer

MAX_PDF_PAGES = 16
MAX_PAGE_CHARS = 24000
MAX_TABLE_EDGES = 1800
PAGE_HEADER_LINES = 10
PROFIT_HEADER_LINES = 30
PROFIT_TITLE = re.compile(r"^(?:母公司|单体|个别)?(?:利润表|损益表)(?:$|[(_—-])")
LEDGER_TITLE = re.compile(r"^(?:末级)?科目余额(?:汇总)?表(?:$|[(_—-])")
PAGE_MARKER = re.compile(r"^(?:页码:)?第?([1-9][0-9]?)页(?:[/,]?共)([1-9][0-9]?)页$")
LAYOUT_BY_TITLE = {
    UNIFIED_TITLE: VAT_GENERAL_UNIFIED,
    VAT_MAIN_TITLE: VAT_GENERAL_LEGACY,
    VAT_SMALL_TITLE: VAT_SMALL_LEGACY,
    STAMP_MAIN_TITLE: STAMP_MAIN,
    STAMP_TITLE: STAMP_SOURCE,
}
STAMP_LAYOUTS = {STAMP_MAIN, STAMP_SOURCE}
REQUIRED_HEADERS = {
    VAT_GENERAL_UNIFIED: ("栏次", GENERAL_CURRENT),
    VAT_GENERAL_LEGACY: ("栏次", "一般项目"),
    VAT_SMALL_LEGACY: ("栏次", "本期数", "本年累计"),
}
LAST_TAX_ROW = {VAT_GENERAL_UNIFIED: "0C02", VAT_GENERAL_LEGACY: "34", VAT_SMALL_LEGACY: "22"}


def _compact(value: str | None) -> str:
    return "".join(clean(value).split())


def _printed_title(value: str) -> str:
    return re.sub(r"^[A-Z][0-9]{4,6}(?=《)", "", _compact(value)).strip("《》")


def _is_sales_title(titles: set[str]) -> bool:
    for base in (_compact(VAT_SALES_TITLE), "增值税纳税申报表附列资料(一)"):
        if titles & {base, f"{base}(本期销售情况明细)", f"{base}(本期销售情况明细表)"}:
            return True
    return False


@contextmanager
def _open_document(data: bytes):
    if not data.startswith(b"%PDF-"):
        raise ValueError("请上传有效的 PDF 文件。")
    try:
        with pdfplumber.open(BytesIO(data)) as document:
            if len(document.pages) > MAX_PDF_PAGES:
                raise ValueError(f"PDF 超过 {MAX_PDF_PAGES} 页，请按所属期或报表分别导出。")
            yield document
    except (PdfminerException, PDFException, PSEOF) as exc:
        original = exc.args[0] if isinstance(exc, PdfminerException) and exc.args else exc
        if isinstance(original, (PDFPasswordIncorrect, PDFEncryptionError)):
            raise ValueError("PDF 已加密，请上传可读取的报表。") from exc
        raise ValueError("PDF 结构无法解析，请重新导出报表。") from exc


def _page_text(page) -> str:
    if len(page.chars) > MAX_PAGE_CHARS:
        raise ValueError("PDF 页面内容过多，请单独导出所需报表。")
    content = page.extract_text() or ""
    if _compact(DRAFT_NOTICE) in _compact(content):
        raise ValueError("此 PDF 是 TaxCompiler-Agent 的申报草稿，请上传税务系统导出的报表。")
    return content


def _check_table_edges(page) -> None:
    if len(page.edges) > MAX_TABLE_EDGES:
        raise ValueError("PDF 表格结构过于复杂，请单独导出所需报表或改用 Excel。")


def _main_table(page, layout: str) -> list[tuple]:
    candidates = []
    for table in page.extract_tables():
        for row in table[:PAGE_HEADER_LINES]:
            columns = tuple(_compact(cell) for cell in row)
            if layout == VAT_GENERAL_UNIFIED and "一般项目本期金额" in columns:
                columns = tuple(GENERAL_CURRENT if cell == "一般项目本期金额" else cell for cell in columns)
            if set(REQUIRED_HEADERS[layout]) <= set(columns):
                candidates.append((table, columns.index("栏次")))
    if len(candidates) != 1:
        raise ValueError("PDF 主表的栏次或金额列无法唯一定位，请重新导出有完整表格线的主表。")
    table, code_column = candidates[0]
    if not any(_row_code(row[code_column]).upper() == LAST_TAX_ROW[layout] for row in table):
        raise ValueError("PDF 主表的税款缴纳栏不完整。请提供未截断的单页主表。")
    return [tuple(row) for row in table]


def _stamp_table(page, layout: str) -> list[tuple]:
    def has_header(table) -> bool:
        for row in table[:PAGE_HEADER_LINES]:
            columns = {_label(value) for value in row}
            if not columns & STAMP_TOPIC_HEADERS or not columns & STAMP_BASE_HEADERS:
                continue
            if layout == STAMP_SOURCE or ("税种" in columns and columns & STAMP_DUE_HEADERS):
                return True
        return False

    candidates = [table for table in page.extract_tables() if has_header(table)]
    if len(candidates) != 1:
        raise ValueError("印花税 PDF 缺少可唯一定位的税目及计税金额列，请导出税目明细。")
    return [tuple(row) for row in candidates[0]]


def _stamp_source_details(page: Page) -> tuple[tuple[str, ...], list[tuple]]:
    _check_table_edges(page)
    rows = _stamp_table(page, STAMP_SOURCE)
    for index, row in enumerate(rows[:PAGE_HEADER_LINES]):
        labels = tuple(_label(value) for value in row)
        if STAMP_TOPIC_HEADERS.intersection(labels) and STAMP_BASE_HEADERS.intersection(labels):
            return labels, rows[index + 1:]
    raise ValueError("印花税税源明细续页缺少表头。")


def _sales_table(page) -> tuple[bool, list[tuple]]:
    candidates = []
    legacy_columns = {VAT_APPENDIX_HEADER_SALES, VAT_APPENDIX_HEADER_OUTPUT}
    for table in page.extract_tables():
        rows = [tuple(row) for row in table]
        preview = rows[:PAGE_HEADER_LINES]
        if unified_appendix(preview):
            candidates.append((True, rows))
        if any(legacy_columns <= {_label(value) for value in row} for row in preview):
            candidates.append((False, rows))
    if len(candidates) != 1:
        raise ValueError("PDF 销售附表的栏次无法唯一定位，请上传表格线完整的单页销售附表。")
    return candidates[0]


def _input_table(page: Page) -> list[tuple]:
    """Collect the recognized sections, which may be separate PDF table grids."""
    rows = []
    for table in page.extract_tables():
        tax_column = None
        for row in table:
            normalized = tuple(_label(value) for value in row)
            if normalized[:2] == ("项目", "栏次") and normalized.count("税额") == 1:
                tax_column = normalized.index("税额")
                continue
            if len(row) < 2 or (code := _row_code(_compact(row[1])).upper()) not in INPUT_APPENDIX_CELLS:
                continue
            _, expected_column = INPUT_APPENDIX_CELLS[code]
            if tax_column != expected_column or expected_column >= len(row):
                raise ValueError(f"PDF 进项附表的 {code} 税额列无法定位。")
            rows.append((row[0], code, *row[2:]))
    codes = {row[1] for row in rows}
    if codes != INPUT_APPENDIX_CELLS.keys():
        raise ValueError("PDF 进项附表栏次不完整，请提供表格线完整的单页附表。")
    return rows


@dataclass(frozen=True)
class _ReturnPage:
    page: Page
    header: list[tuple[str]]
    layouts: set[str]
    business: bool
    sales: bool
    inputs: bool
    stamp_source: list[tuple] | None = None

    @property
    def recognized(self) -> bool:
        return bool(self.layouts or self.business or self.sales or self.inputs)


def _return_page(page: Page, content: str) -> _ReturnPage:
    header = content.splitlines()[:PAGE_HEADER_LINES]
    titles = {_printed_title(line) for line in header}
    layouts = {layout for title, layout in LAYOUT_BY_TITLE.items() if _compact(title) in titles}
    input_title = _compact(INPUT_APPENDIX_TITLE)
    inputs = bool(titles & {input_title, f"{input_title}({INPUT_APPENDIX_CAPTION})"})
    return _ReturnPage(page, [(line,) for line in header], layouts, BUSINESS_INFO_TITLE in titles,
                       _is_sales_title(titles), inputs)


def _combine_stamp_source_pages(pages: list[_ReturnPage], texts: list[str]) -> list[_ReturnPage]:
    result = []
    index = 0
    while index < len(pages):
        section = pages[index]
        marker = _page_marker(texts[index].splitlines(), "印花税税源表") if STAMP_SOURCE in section.layouts else None
        if marker is None or marker == (1, 1):
            result.append(section)
            index += 1
            continue
        first, total = marker
        if first != 1 or index + total > len(pages):
            raise ValueError(f"PDF 第 {section.page.page_number} 页起的印花税税源表页码不完整，请上传完整报表。")
        period = row_period(None, _context(section.header, set()))
        header, details = _stamp_source_details(section.page)
        for offset in range(1, total):
            following = pages[index + offset]
            page = following.page
            marker = _page_marker(texts[index + offset].splitlines(), "印花税税源表")
            if (marker != (offset + 1, total) or following.layouts - {STAMP_SOURCE}
                    or following.business or following.inputs or following.sales):
                raise ValueError(f"PDF 第 {page.page_number} 页不是连续的印花税税源表第 {offset + 1} 页。")
            row_period(None, _context(following.header, {period}))
            columns, rows = _stamp_source_details(page)
            if columns != header:
                raise ValueError(f"PDF 第 {page.page_number} 页的印花税税源表列名或顺序与首页不一致。")
            if not rows:
                raise ValueError(f"PDF 第 {page.page_number} 页缺少印花税税源明细。")
            details.extend(rows)
        result.append(replace(section, stamp_source=[header, *details]))
        index += total
    return result


def _return_page_groups(
    pages: list[_ReturnPage], inherited: set[str], *, batch: bool,
) -> list[tuple[list[_ReturnPage], set[str]]]:
    if not batch:
        return [(pages, inherited)]
    marked = [(page, _context(page.header, set())) for page in pages if page.recognized]
    periods = set().union(*(periods for _, periods in marked))
    if len(periods) <= 1:
        return [(pages, inherited)]
    if not inherited <= periods:
        raise ValueError("多期 PDF 的文件名与页内申报所属期冲突。")
    grouped: dict[str, list[_ReturnPage]] = {}
    for page, context in marked:
        if len(context) != 1:
            raise ValueError(f"多期 PDF 第 {page.page.page_number} 页须标有唯一申报所属期，"
                             "请按所属期分别上传无法确认归属的申报资料。")
        grouped.setdefault(next(iter(context)), []).append(page)
    return [(group, {period}) for period, group in sorted(grouped.items())]


def _read_pdf_return_group(pages: list[_ReturnPage], inherited: set[str]) -> list[dict]:
    forms: dict[str, list[tuple]] = {}
    business = []
    new_sales = []
    new_inputs = []
    for section in pages:
        page, header_rows, layouts = section.page, section.header, section.layouts
        if section.recognized:
            _check_table_edges(page)
        if section.inputs:
            if layouts or section.business or section.sales or new_inputs:
                raise ValueError("PDF 含多份进项附表或主附表无法分开，请按所属期分别上传。")
            new_inputs = header_rows + _input_table(page)
            continue
        if section.sales:
            if layouts or VAT_SALES_LEGACY in forms or new_sales:
                raise ValueError("PDF 含多份销售附表或主附表无法分开，请按所属期分别上传。")
            unified, table = _sales_table(page)
            if unified:
                new_sales = header_rows + table
            else:
                forms[VAT_SALES_LEGACY] = header_rows + table
            continue
        if section.business:
            rows = [tuple(row) for table in page.extract_tables() for row in table]
            business.append(("业务信息表", header_rows + rows))
        if not layouts:
            continue
        if len(layouts) != 1:
            raise ValueError("PDF 同一页面识别到多种申报表，请分别上传。")
        layout = next(iter(layouts))
        if layout in STAMP_LAYOUTS:
            if layout in forms:
                raise ValueError("PDF 含多份同类印花税表，请按所属期分别上传。")
            table = section.stamp_source if section.stamp_source is not None else _stamp_table(page, layout)
        else:
            if forms.keys() - STAMP_LAYOUTS - {VAT_SALES_LEGACY}:
                raise ValueError("PDF 含多份增值税主表，请按所属期分别上传。")
            table = _main_table(page, layout)
        forms[layout] = header_rows + table
    if new_sales and VAT_GENERAL_UNIFIED not in forms:
        raise ValueError("新版销售附表须与同一期新版增值税主表放在同一 PDF。")
    if new_inputs and VAT_GENERAL_UNIFIED not in forms:
        raise ValueError("新版进项附表须与同一期新版增值税主表放在同一 PDF。")
    if VAT_SALES_LEGACY in forms and forms.keys() & {VAT_GENERAL_UNIFIED, VAT_SMALL_LEGACY}:
        raise ValueError("旧版一般纳税人销售附表与 PDF 中的主表类型不一致。")
    if not forms:
        raise ValueError("PDF 未识别到增值税主表或印花税申报资料。")
    periods, qualifications = workbook_metadata(business)
    records = []
    for layout, rows in forms.items():
        if layout == VAT_GENERAL_UNIFIED:
            main = read_unified_main(rows, inherited | periods, qualifications, new_sales, input_appendix=new_inputs)
            if new_inputs:
                row_period(None, _context(new_inputs[:PAGE_HEADER_LINES], {main[0]["期间"]}))
            if new_sales:
                row_period(None, _context(new_sales[:PAGE_HEADER_LINES], {main[0]["期间"]}))
            records.extend(main)
        elif layout == VAT_SALES_LEGACY:
            context = _context(forms.get(VAT_GENERAL_LEGACY, [])[:PAGE_HEADER_LINES], inherited)
            records.extend(read_official(layout, rows, context))
        else:
            records.extend(read_official(layout, rows, inherited))
    if not records:
        raise ValueError("PDF 缺少已填报的买卖合同或租赁合同税目金额。")
    return records


def read_pdf_return(name: str, data: bytes, *, batch: bool = False) -> list[dict]:
    inherited = period_labels(Path(name).stem)
    with _open_document(data) as document:
        contents = [(page, _page_text(page)) for page in document.pages]
        if not any(content.strip() for _, content in contents):
            raise ValueError("PDF 缺少文字层。请上传可选取文字的原始申报表或 Excel。")
        pages = [_return_page(page, content) for page, content in contents]
        if not any(page.recognized for page in pages):
            raise ReportTypeNotFound("PDF 未识别到增值税主表或印花税申报资料。")
        taxpayer = same_taxpayer(header_taxpayer(page.header) for page in pages)
        if any(STAMP_SOURCE in page.layouts for page in pages):
            pages = _combine_stamp_source_pages(pages, [content for _, content in contents])
            if not all(page.recognized for page in pages):
                raise ValueError("PDF 印花税税源表可能存在无法定位的续页，请保留完整页码、所属期及表头，或使用 Excel。")
        records = [row for group, context in _return_page_groups(pages, inherited, batch=batch)
                   for row in _read_pdf_return_group(group, context)]
    return [row | {"_taxpayer": taxpayer} for row in records]


def _table_with_context(page: Page, table) -> list[tuple]:
    left, top, right, _ = page.bbox
    front = (page.crop((left, top, right, table.bbox[1])).extract_text() or "" if table.bbox[1] > top else "")
    return [(line,) for line in front.splitlines()] + [tuple(row) for row in table.extract()]


def _page_marker(lines: list[str], label: str) -> tuple[int, int] | None:
    markers = {tuple(int(value) for value in match.groups()) for line in lines
               if (match := PAGE_MARKER.fullmatch(_compact(line)))}
    if len(markers) > 1:
        raise ValueError(f"同页有冲突的{label}页码。")
    if not markers:
        return None
    index, total = markers.pop()
    if not 1 <= index <= total <= MAX_PDF_PAGES:
        raise ValueError(f"{label}页码无效或总页数超过 {MAX_PDF_PAGES} 页。")
    return index, total


def _ledger_page_rows(page: Page, inherited: set[str]) -> list[dict]:
    _check_table_edges(page)
    tables = [records for table in page.find_tables()
              if (records := read_ledger_grid("科目余额表", _table_with_context(page, table), inherited))]
    if len(tables) != 1 or len({row["期间"] for row in tables[0]}) != 1:
        raise ValueError("须有唯一的科目表格及明确所属期，并标明借贷发生额。")
    return tables[0]


@dataclass(frozen=True)
class _LedgerContinuation:
    period: str
    next_page: int
    total: int


def _profit_page_record(page: Page, inherited: set[str]) -> dict:
    _check_table_edges(page)
    candidates = [rows for table in page.find_tables()
                  if profit_table(rows := _table_with_context(page, table))]
    if len(candidates) != 1:
        raise ValueError("须有唯一、表格线完整的营业收入表格。")
    return read_profit(candidates[0], inherited)


def read_pdf_financial(name: str, data: bytes, *, batch: bool = False, separate_sources: bool = False,
                       auxiliary_pages: list[str] | None = None) -> list[dict]:
    inherited = None
    profits: dict[str, dict] = {}
    ambiguous_profit_scope = False
    ledger_rows = []
    auxiliary = []
    unknown = []
    has_text = False
    continuation: _LedgerContinuation | None = None
    with _open_document(data) as document:
        for page in document.pages:
            content = _page_text(page)
            has_text |= bool(content.strip())
            lines = content.splitlines()
            titles = [_printed_title(line) for line in lines[:PROFIT_HEADER_LINES]]
            is_ledger = any(LEDGER_TITLE.match(title) for title in titles)
            is_consolidated = consolidated_profit("", [(title,) for title in titles])
            is_profit = is_consolidated or any(PROFIT_TITLE.match(title) for title in titles)
            if is_ledger and is_profit:
                raise ValueError(f"PDF 第 {page.page_number} 页同时含科目余额表和利润表标题，请按报表分页。")
            if (is_ledger or is_profit) and inherited is None:
                inherited = period_labels(Path(name).stem)
                if batch and len(inherited) > 1:
                    inherited = set()
            if is_ledger or continuation is not None:
                try:
                    marker = _page_marker(lines, "余额表")
                    context = inherited or set()
                    if continuation is not None:
                        expected = (continuation.next_page, continuation.total)
                        if marker != expected or is_profit or any(title in LAYOUT_BY_TITLE for title in titles):
                            raise ValueError(f"余额表缺少连续的第 {expected[0]} 页（共 {expected[1]} 页）或页码与报表冲突。")
                        context = {continuation.period}
                    elif marker and marker[0] != 1:
                        raise ValueError("余额表页码须从第 1 页开始，请上传完整报表。")
                    rows = _ledger_page_rows(page, context)
                    if marker and marker[0] < marker[1]:
                        continuation = _LedgerContinuation(rows[0]["期间"], marker[0] + 1, marker[1])
                    else:
                        continuation = None
                except ValueError as exc:
                    raise ValueError(f"PDF 科目余额表第 {page.page_number} 页。{exc}") from exc
                ledger_rows.extend(rows)
            elif is_consolidated:
                auxiliary.append((page.page_number, CONSOLIDATED_PROFIT))
            elif is_profit:
                try:
                    record = _profit_page_record(page, inherited or set())
                    period = record["期间"]
                    if period in profits or (profits and not batch):
                        raise ValueError("PDF 有多份利润表，请按期间和报表范围分别上传。")
                    ambiguous_profit_scope |= not any(
                        PROFIT_TITLE.match(title) and title.startswith(('母公司', '单体', '个别')) for title in titles
                    )
                    profits[period] = record
                except ValueError as exc:
                    raise ValueError(f"PDF 利润表第 {page.page_number} 页。{exc}") from exc
            elif batch and (kind := auxiliary_financial_type((line,) for line in lines)):
                auxiliary.append((page.page_number, kind))
            else:
                unknown.append(page.page_number)
        if continuation is not None:
            raise ValueError(f"PDF 科目余额表缺少第 {continuation.next_page} 页及后续内容，请导出完整报表。")
        if ambiguous_profit_scope and any(kind == CONSOLIDATED_PROFIT for _, kind in auxiliary):
            raise ValueError('PDF 有多份利润表，合并报表以外的利润表未明确单体口径，请分开上传。')
        if auxiliary and len(auxiliary) == len(document.pages):
            raise AuxiliaryFinancialReports(name, (kind for _, kind in auxiliary))
    if not has_text:
        raise ValueError("PDF 缺少文字层。请上传可选取文字的余额表、利润表或 Excel。")
    if not ledger_rows and not profits:
        raise ReportTypeNotFound("PDF 未识别到有完整表格线的余额表或利润表，请单独导出报表或改用 Excel。")
    if unknown:
        pages = "、".join(map(str, unknown))
        raise ValueError(f"PDF 第 {pages} 页有未识别的科目余额表续页或其他内容，请按报表分别导出。")
    if not batch and ledger_rows and profits:
        raise ValueError("单份报表读取不接受同时含科目余额表和利润表的 PDF，请使用批量导入。")
    same_taxpayer(row["_taxpayer"] for row in (*ledger_rows, *profits.values()))
    if auxiliary_pages is not None:
        auxiliary_pages.extend(f"第 {number} 页 · {kind}" for number, kind in auxiliary)
    ledger_periods = {row["期间"] for row in ledger_rows}
    return ledger_rows + [row for period, row in profits.items() if separate_sources or period not in ledger_periods]
