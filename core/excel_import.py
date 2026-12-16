"""Recognize spreadsheet and delimited exports by column semantics and reporting period."""

from codecs import BOM_UTF16_BE, BOM_UTF16_LE
from contextlib import contextmanager
import csv
from dataclasses import dataclass
from io import BytesIO, StringIO
from itertools import islice
from pathlib import Path
import re
from zipfile import ZipFile

from openpyxl import load_workbook
import xlrd

from .auxiliary_reports import CONSOLIDATED_PROFIT, AuxiliaryFinancialReports, auxiliary_financial_type
from .ledger_money import MONEY_COLUMNS, money_header
from .official_forms import layout_for_preview, read_official
from .periods import ACCOUNT_YEAR, PERIOD_LABELS, clean as _clean, period_from_header, period_labels, row_period
from .schema import DRAFT_NOTICE, FORM, FORM_BY_KEY, MAX_LEDGER_ACCOUNTS, STAMP, STAMP_FORM, STAMP_RENT, VAT, ReportTypeNotFound
from .taxpayer import (
    TAXPAYER_ALIASES, TAXPAYER_COLUMN, TAXPAYER_NAME_ALIASES, TAXPAYER_NAME_COLUMN,
    TaxpayerIdentity, header_taxpayer, header_taxpayer_identity, same_taxpayer,
)
from .profit_import import consolidated_profit, profit_sheet, profit_table, read_profit
from .unified_vat import INPUT_APPENDIX_SHEET, read_unified_main, unified_appendix, unified_main, workbook_metadata

MAX_EXPANDED_BYTES = 64 * 1024 * 1024
MAX_ROWS = MAX_LEDGER_ACCOUNTS
MAX_BATCH_PERIODS = 36
MAX_BATCH_SHEETS = 64
HEADER_SEARCH_ROWS = 35
MAX_COLUMNS = 80
TEXT_DELIMITERS = {".csv": ",", ".tsv": "\t"}

LEDGER_COLUMNS = ("期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额")
MOVEMENT_COLUMNS = LEDGER_COLUMNS[-2:]
OPENING_COLUMNS = ("期初借方余额", "期初贷方余额")
CURRENT_MOVEMENT_PREFIXES = ("本期", "当期", "本月", "本季", "本季度")
MOVEMENT_CADENCE = {"本月": "M", "本季": "Q", "本季度": "Q"}
PARENT_ACCOUNT = "上级科目编码"
ACCOUNT_LEVEL = "科目级次"
AUXILIARY_DETAIL = "辅助核算"
RETURN_COLUMNS = ("期间", "税种", "栏位编码", "栏位名称", "申报金额")
LEDGER_SHEET = "末级科目余额表"
RETURN_SHEETS = ("印花税申报表", "增值税申报表")

LEDGER_ALIASES = {
    **MONEY_COLUMNS,
    ACCOUNT_YEAR: ("年度", "账套年度"),
    "期间": PERIOD_LABELS,
    TAXPAYER_COLUMN: TAXPAYER_ALIASES,
    TAXPAYER_NAME_COLUMN: TAXPAYER_NAME_ALIASES,
    "科目编码": ("科目代码", "科目编号", "会计科目编码", "会计科目代码"),
    "科目名称": ("会计科目名称", "科目全称", "会计科目"),
    PARENT_ACCOUNT: ("上级科目代码", "上级科目编号", "父级科目编码", "父级科目代码"),
    ACCOUNT_LEVEL: ("科目级别", "科目层级", "级次"),
    AUXILIARY_DETAIL: ("辅助核算项目", "辅助核算组合", "核算维度", "核算项目", "辅助项"),
    **{key: (f"{side}发生额", *(f"{prefix}{before}{side}{after}"
                             for prefix in CURRENT_MOVEMENT_PREFIXES
                             for before in ("", "发生额", "发生") for after in ("", "发生额")))
       for key, side in zip(MOVEMENT_COLUMNS, ("借方", "贷方"))},
    OPENING_COLUMNS[0]: ("期初余额借方", "期初余额借方余额", "期初借方"),
    OPENING_COLUMNS[1]: ("期初余额贷方", "期初余额贷方余额", "期初贷方"),
}
RETURN_ALIASES = {
    ACCOUNT_YEAR: ("年度",),
    "期间": PERIOD_LABELS,
    TAXPAYER_COLUMN: TAXPAYER_ALIASES,
    "税种": ("税种名称",),
    "栏位编码": ("栏次编码", "申报项目编码"),
    "栏位名称": ("栏次名称", "申报项目", "项目名称", "项目"),
    "申报金额": ("本期金额", "本期数", "金额"),
}
FORM_ALIASES = {
    "stamp_goods_base": ("买卖合同计税金额",),
    "stamp_goods_due": ("买卖合同应纳税额",),
    "stamp_rent_base": ("租赁合同计税金额",),
    "stamp_rent_due": ("租赁合同应纳税额",),
    "vat_input_tax": ("本期可抵扣进项税额",),
    "vat_goods_sales": ("货物销售额",),
    "vat_service_sales": ("咨询服务销售额",),
    "vat_service_output": ("咨询服务销项税额",),
}
NON_DETAIL_ROWS = {"合计", "总计", "小计", "本页合计"}
LEDGER_SECTIONS = {
    *(prefix + suffix for prefix in (*CURRENT_MOVEMENT_PREFIXES, "上期", "上月", "上季", "上季度", "上年同期")
      for suffix in ("", "发生额")),
    "期初余额", "期末余额", "年初余额", "年末余额", "本年累计", "本年累计发生额", "上年累计", "上年累计发生额",
}
CUMULATIVE_LEDGER_ALIASES = LEDGER_ALIASES | {
    "本期借方发生额": ("本年累计借方", "本年累计借方发生额", "本年累计发生额借方", "本年累计发生额借方发生额"),
    "本期贷方发生额": ("本年累计贷方", "本年累计贷方发生额", "本年累计发生额贷方", "本年累计发生额贷方发生额"),
}


def _header(value: object) -> str:
    return re.sub(r"[\s:()/]", "", _clean(value))


def _columns(headers: list[str], aliases: dict[str, tuple[str, ...]]) -> dict[str, int]:
    fields = {}
    for key, synonyms in aliases.items():
        accepted = {_header(value) for value in (key, *synonyms)}
        positions = [index for index, value in enumerate(headers) if value in accepted]
        if len(positions) > 1:
            raise ValueError(f"表头有多个“{key}”候选列，请保留当期申报口径对应的一列。")
        if positions:
            fields[key] = positions[0]
    return fields


def _ledger_headers(headers: list[str], previous: list[str]) -> list[str]:
    if not LEDGER_SECTIONS.intersection(previous):
        return headers
    result = []
    section = ""
    for parent, label in zip(previous, headers):
        if parent:
            section = parent
        if section in LEDGER_SECTIONS and label in {"借方", "贷方", "借方发生额", "贷方发生额", "借方余额", "贷方余额"}:
            result.append(section + label)
        else:
            result.append(label or parent)
    return result


@dataclass(frozen=True)
class _LedgerBasis:
    cumulative: bool
    cadence: str | None


def _ledger_basis(headers: list[str], columns: dict[str, int], cumulative: bool) -> _LedgerBasis:
    selected = [headers[columns[key]] for key in MOVEMENT_COLUMNS]
    cadence = {frequency for prefix, frequency in MOVEMENT_CADENCE.items()
               if any(label.startswith(prefix) for label in selected)}
    if len(cadence) > 1:
        raise ValueError("余额表借方和贷方的本月、本季发生额口径冲突。")
    return _LedgerBasis(cumulative, next(iter(cadence), None))


def _table(sheet, aliases: dict, ledger: bool):
    rows = sheet.iter_rows(max_col=min(sheet.max_column or MAX_COLUMNS, MAX_COLUMNS))
    required = {"科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"} if ledger else {"申报金额"}
    period_evidence = period_labels(sheet.title)
    front = []
    previous = []
    for number, row in enumerate(rows, start=1):
        if number > HEADER_SEARCH_ROWS:
            break
        raw_headers = [_header(cell.value) for cell in row]
        headers = _ledger_headers(raw_headers, previous) if ledger else raw_headers
        cols = _columns(headers, aliases)
        cumulative = False
        if ledger and not required <= cols.keys() and not {"本期借方发生额", "本期贷方发生额"} & cols.keys():
            cols = _columns(headers, CUMULATIVE_LEDGER_ALIASES)
            cumulative = True
        if required <= cols.keys() and (ledger or {"栏位名称", "栏位编码"} & cols.keys()):
            identity = header_taxpayer_identity(front) if ledger else None
            taxpayer = (identity.fingerprint if identity else None) if ledger else header_taxpayer(front)
            basis = _ledger_basis(headers, cols, cumulative) if ledger else None
            return rows, cols, number, period_evidence, basis, taxpayer, identity, (money_header(front) if ledger else {})
        values = [cell.value for cell in row]
        front.append(values)
        period_evidence.update(period_from_header(values))
        previous = raw_headers
    return None


def _ledger_footer(row: dict) -> bool:
    code = _clean(row.get("科目编码"))
    return code in NON_DETAIL_ROWS or (not code and _clean(row.get("科目名称")) in NON_DETAIL_ROWS)


def _ledger_row(row: dict) -> dict:
    for field in ("科目编码", PARENT_ACCOUNT):
        value = row.get(field)
        if isinstance(value, int) or isinstance(value, float) and value.is_integer():
            value = str(int(value))
        row[field] = _clean(value)
    row["科目名称"] = _clean(row.get("科目名称"))
    # Accounting exports often leave the unused side blank on a posted account.
    debit, credit = MOVEMENT_COLUMNS
    for key, other in ((debit, credit), (credit, debit)):
        if row.get(key) in (None, "") and row.get(other) not in (None, ""):
            row[key] = 0
    return row


def _tax_from_title(title: str) -> str:
    matches = [tax for tax in (STAMP, VAT) if tax in title]
    return matches[0] if len(matches) == 1 else ""


def _return_row(row: dict, sheet_title: str) -> dict | None:
    code = _clean(row.get("栏位编码"))
    label = _clean(row.get("栏位名称"))
    if not code and label in NON_DETAIL_ROWS:
        return None
    tax = _clean(row.get("税种")) or _tax_from_title(sheet_title)
    if not code:
        matches = [field for field in (*FORM, *STAMP_FORM[STAMP_RENT]) if not field.audit and (not tax or field.tax == tax)
                   and label in (field.label, *FORM_ALIASES.get(field.key, ()))]
        if len(matches) != 1:
            raise ValueError(f"无法匹配申报项目“{label}”。请提供可识别的栏位名称或编码。")
        code = matches[0].key
    if code in FORM_BY_KEY:
        label = label or FORM_BY_KEY[code].label
        tax = tax or FORM_BY_KEY[code].tax
    row.update({"栏位编码": code, "栏位名称": label, "税种": tax})
    return row


@dataclass(frozen=True)
class _TableCell:
    value: object
    data_type: str = ""


@dataclass(frozen=True)
class _LedgerGrid:
    title: str
    rows: list[tuple]

    @property
    def max_column(self) -> int:
        return max(map(len, self.rows), default=0)

    def iter_rows(self, *, max_col: int):
        for row in self.rows:
            yield tuple(_TableCell(row[index] if index < len(row) else None) for index in range(max_col))


def _ledger_detail(
    raw: dict, context: set[str], basis: _LedgerBasis, identity: TaxpayerIdentity | None, monetary_basis: dict,
) -> dict:
    record = _ledger_row(raw)
    period = row_period(raw.get("期间"), context, year=raw.get(ACCOUNT_YEAR))
    if basis.cadence is not None and period[4] != basis.cadence:
        raise ValueError("余额表本月或本季发生额列与所属期口径不一致。")
    record["期间"] = period
    record["_taxpayer"] = identity.fingerprint if identity is not None else None
    if identity is not None:
        record["_taxpayer_identity"] = identity
    if monetary_basis:
        record["_ledger_money"] = monetary_basis
    if basis.cumulative:
        record["_cumulative"] = True
    return record


def read_ledger_grid(title: str, rows: list[tuple], inherited: set[str]) -> list[dict]:
    table = _table(_LedgerGrid(title, rows), LEDGER_ALIASES, True)
    if table is None:
        return []
    details, columns, _, context, basis, _, identity, monetary_basis = table
    context |= inherited
    result = []
    for row in details:
        raw = {key: row[position].value for key, position in columns.items()}
        if all(not _clean(value) for value in raw.values()) or _ledger_footer(raw):
            continue
        result.append(_ledger_detail(raw, context, basis, identity, monetary_basis))
    return result


class _XlsSheet:
    def __init__(self, sheet, datemode: int):
        self._sheet = sheet
        self.datemode = datemode
        self.title = sheet.name
        self.max_column = sheet.ncols

    def iter_rows(self, *, max_col: int, max_row: int | None = None):
        rows = min(self._sheet.nrows, max_row) if max_row is not None else self._sheet.nrows
        for index in range(rows):
            output = []
            for cell in self._sheet.row_slice(index, 0, max_col):
                if cell.ctype in {xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK}:
                    output.append(_TableCell(None))
                elif cell.ctype == xlrd.XL_CELL_DATE:
                    output.append(_TableCell(xlrd.xldate_as_datetime(cell.value, self.datemode)))
                elif cell.ctype == xlrd.XL_CELL_ERROR:
                    output.append(_TableCell(cell.value, "e"))
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    output.append(_TableCell(bool(cell.value)))
                else:
                    output.append(_TableCell(cell.value))
            yield tuple(output)


class _DelimitedSheet:
    max_column = MAX_COLUMNS

    def __init__(self, file: Path, data: bytes):
        self.title = file.stem
        suffix = file.suffix.lower()
        self.format = suffix[1:].upper()
        self.delimiter = TEXT_DELIMITERS[suffix]
        try:
            if data.startswith((BOM_UTF16_LE, BOM_UTF16_BE)):
                self.text = data.decode("utf-16")
            else:
                try:
                    self.text = data.decode("utf-8-sig")
                except UnicodeDecodeError:
                    self.text = data.decode("gb18030")
        except UnicodeDecodeError as exc:
            raise ValueError(f"{self.format} 编码应为 UTF-8、GB18030 或带 BOM 的 UTF-16。") from exc
        if "\x00" in self.text:
            raise ValueError(f"{self.format} 含无效字符，请使用 UTF-8、GB18030 或带 BOM 的 UTF-16 重新导出。")

    def iter_rows(self, *, max_col: int, max_row: int | None = None):
        with StringIO(self.text, newline="") as stream:
            reader = csv.reader(stream, delimiter=self.delimiter, strict=True)
            try:
                for row in islice(reader, max_row):
                    if len(row) > max_col:
                        raise ValueError(f"{self.format} 第 {reader.line_num} 行超过 {max_col} 列。")
                    cells = [_TableCell(value if value.strip() else None) for value in row]
                    cells.extend([_TableCell(None)] * (max_col - len(cells)))
                    yield tuple(cells)
            except csv.Error as exc:
                separator = "逗号" if self.delimiter == "," else "制表符"
                raise ValueError(f"{self.format} 第 {reader.line_num} 行格式无效，请导出{separator}分隔文件。") from exc


@contextmanager
def _open_sheets(name: str, data: bytes):
    file = Path(name)
    if file.suffix.lower() in TEXT_DELIMITERS:
        yield [_DelimitedSheet(file, data)], None
        return
    if file.suffix.lower() == ".xls":
        book = xlrd.open_workbook(file_contents=data, on_demand=True)
        try:
            yield [_XlsSheet(book.sheet_by_index(i), book.datemode) for i in range(book.nsheets)], None
        finally:
            book.release_resources()
        return
    with ZipFile(BytesIO(data)) as archive:
        if sum(item.file_size for item in archive.infolist()) > MAX_EXPANDED_BYTES:
            raise ValueError("Excel 解压体积超过 64 MiB。")
    book = load_workbook(BytesIO(data), read_only=True, keep_links=False)
    cached = None

    def cached_sheet(title: str):
        nonlocal cached
        if cached is None:
            cached = load_workbook(BytesIO(data), read_only=True, keep_links=False, data_only=True)
        return cached[title]

    try:
        yield book.worksheets, cached_sheet
    finally:
        if cached is not None:
            cached.close()
        book.close()


def _values(sheet, *, limit: int, reject_errors: bool = False) -> list[tuple]:
    width = min(sheet.max_column or MAX_COLUMNS, MAX_COLUMNS)
    rows = []
    for row in sheet.iter_rows(max_col=width, max_row=limit):
        if reject_errors and any(getattr(cell, "data_type", "") == "e" for cell in row):
            raise ValueError(f"工作表“{sheet.title}”有错误单元格，请先重新导出申报表。")
        rows.append(tuple(cell.value for cell in row))
    return rows


def _official_values(sheet, cached_sheet) -> list[tuple]:
    actual = cached_sheet(sheet.title) if cached_sheet is not None else sheet
    values = _values(actual, limit=MAX_ROWS + 1, reject_errors=True)
    if len(values) > MAX_ROWS:
        raise ValueError(f"工作表“{sheet.title}”超过 {MAX_ROWS} 行。")
    return values


def read_tabular(name: str, data: bytes, *, ledger: bool, batch: bool = False,
                 separate_sources: bool = False, auxiliary_sections: list[str] | None = None) -> list[dict]:
    records = []
    profits = []
    tables = 0
    ledger_periods = set()
    row_limit = MAX_ROWS * MAX_BATCH_PERIODS if batch else MAX_ROWS
    with _open_sheets(name, data) as (sheets, cached_sheet):
        if batch and len(sheets) > MAX_BATCH_SHEETS:
            raise ValueError(f"工作簿超过 {MAX_BATCH_SHEETS} 张工作表，请按范围分批导入。")
        profit_sheets = set()
        consolidated = set()
        if ledger:
            auxiliary = []
            for sheet in sheets:
                preview = _values(sheet, limit=HEADER_SEARCH_ROWS)
                if consolidated_profit(sheet.title, preview):
                    consolidated.add(sheet.title)
                    auxiliary.append(CONSOLIDATED_PROFIT)
                elif profit_sheet(sheet.title, preview):
                    profit_sheets.add(sheet.title)
                elif batch and (kind := auxiliary_financial_type(preview)):
                    auxiliary.append(kind)
            if auxiliary and len(auxiliary) == len(sheets):
                raise AuxiliaryFinancialReports(name, auxiliary)
        file_periods = period_labels(Path(name).stem)
        if batch and len(file_periods) > 1:
            file_periods = set()
        previews = {sheet.title: _values(sheet, limit=12) for sheet in sheets} if not ledger else {}
        if any(preview and preview[0] and DRAFT_NOTICE in _clean(preview[0][0])
               for preview in previews.values()):
            raise ValueError("此文件是 TaxCompiler-Agent 的申报草稿，请上传税务系统导出的已申报表。")
        unified = {title for title, preview in previews.items() if unified_main(title, preview)}
        metadata = workbook_metadata(list(previews.items())) if unified else (set(), set())
        business_taxpayer = same_taxpayer(header_taxpayer(previews.get(title, ())) for title in ("封面", "业务信息表"))
        appendix = [sheet for sheet in sheets if unified and unified_appendix(previews[sheet.title])]
        input_appendix = next((sheet for sheet in sheets if unified and sheet.title == INPUT_APPENDIX_SHEET), None)
        if len(appendix) > 1 or (len(unified) > 1 and (appendix or input_appendix is not None)):
            raise ValueError("新版增值税主附表无法唯一配对，请按所属期分别上传原工作簿。")
        appendix_rows = _official_values(appendix[0], cached_sheet) if appendix else []
        input_rows = _official_values(input_appendix, cached_sheet) if input_appendix is not None else []
        for sheet in sheets:
            if sheet.title in consolidated:
                if auxiliary_sections is not None:
                    auxiliary_sections.append(f"工作表“{sheet.title}” · {CONSOLIDATED_PROFIT}")
                continue
            if sheet.title in profit_sheets:
                try:
                    profits.append(read_profit(_official_values(sheet, cached_sheet), file_periods | period_labels(sheet.title)))
                except ValueError as exc:
                    if batch:
                        raise ValueError(f"工作表“{sheet.title}”。{exc}") from exc
                    profits.append(exc)
                continue
            if not ledger:
                preview = previews[sheet.title]
                if unified and (sheet.title in {"封面", "业务信息表", "减免税申报明细表"}
                                or sheet.title.startswith("附列资料") or sheet in appendix):
                    continue
                if sheet.title in unified:
                    values = _official_values(sheet, cached_sheet)
                    inherited, qualifications = metadata
                    taxpayer = same_taxpayer((header_taxpayer(preview), business_taxpayer,
                                              header_taxpayer(appendix_rows[:8]), header_taxpayer(input_rows[:8])))
                    records.extend(row | {"_taxpayer": taxpayer} for row in read_unified_main(
                        values, file_periods | inherited | period_labels(sheet.title), qualifications, appendix_rows,
                        input_appendix=input_rows,
                    ))
                    tables += 1
                    continue
                if (layout := layout_for_preview(sheet.title, preview)) is not None:
                    values = _official_values(sheet, cached_sheet)
                    taxpayer = header_taxpayer(preview)
                    records.extend(row | {"_taxpayer": taxpayer} for row in read_official(
                        layout, values, file_periods | period_labels(sheet.title),
                    ))
                    tables += 1
                    continue
                if profit_sheet(sheet.title, preview) and profit_table(preview):
                    continue
            table = _table(sheet, LEDGER_ALIASES if ledger else RETURN_ALIASES, ledger)
            if table is None:
                continue
            tables += 1
            if ledger and tables > 1 and not batch:
                raise ValueError("同一文件有多个余额表工作表，请按期间分别导入。")
            rows, columns, header_row, context, basis, taxpayer, identity, monetary_basis = table
            context |= file_periods
            sheet_periods = set()
            saved = None
            saved_index = 0
            for index, row in enumerate(rows, start=header_row + 1):
                if index - header_row > row_limit:
                    raise ValueError(f"工作表“{sheet.title}”超过 {row_limit} 行。")
                cells = {key: row[position] for key, position in columns.items()}
                if all(cell.value is None for cell in cells.values()):
                    continue
                try:
                    raw = {key: cell.value for key, cell in cells.items()}
                    if ledger and _ledger_footer(raw):
                        continue
                    if ledger and any(getattr(cells.get(key), "data_type", "") in {"f", "e"}
                                      for key in OPENING_COLUMNS):
                        for key in OPENING_COLUMNS:
                            cells.pop(key, None)
                            raw.pop(key, None)
                    formulas = {key for key, cell in cells.items() if getattr(cell, "data_type", "") == "f"}
                    errors = any(getattr(cell, "data_type", "") == "e" for cell in cells.values())
                    if errors or (formulas and (not ledger or not formulas <= set(MOVEMENT_COLUMNS) or cached_sheet is None)):
                        raise ValueError("含公式或错误单元格，请使用导出的金额值。")
                    if formulas:
                        if saved is None:
                            saved = cached_sheet(sheet.title).iter_rows(min_row=index, max_col=len(row))
                            saved_index = index - 1
                        for _ in range(index - saved_index):
                            saved_row = next(saved, ())
                        saved_index = index
                        for key in formulas:
                            position = columns[key]
                            cached_cell = saved_row[position] if position < len(saved_row) else None
                            if cached_cell is None or cached_cell.value is None or cached_cell.data_type == "e":
                                raise ValueError("汇总公式缺少有效的已保存金额。"
                                                 "含公式的余额表请在表格软件重算并保存，或导出纯数值。")
                            raw[key] = cached_cell.value
                        raw["_cached_movements"] = True
                    detail = (_ledger_detail(raw, context, basis, identity, monetary_basis) if ledger
                              else _return_row(raw, sheet.title))
                    if detail is not None:
                        if not ledger:
                            detail["期间"] = row_period(raw.get("期间"), context, year=raw.get(ACCOUNT_YEAR))
                            detail["_taxpayer"] = taxpayer
                        sheet_periods.add(detail["期间"])
                        records.append(detail)
                        if len(records) > row_limit:
                            raise ValueError(f"工作簿的明细超过 {row_limit} 行。")
                except ValueError as exc:
                    raise ValueError(f"工作表“{sheet.title}”第 {index} 行。{exc}") from exc
            if ledger and batch:
                if duplicated := sheet_periods & ledger_periods:
                    raise ValueError(f"{'、'.join(sorted(duplicated))} 有多个余额表工作表，请每期保留一份。")
                ledger_periods.update(sheet_periods)
    if ledger and batch and profits:
        return records + [entry for entry in profits if separate_sources or entry["期间"] not in ledger_periods]
    if ledger and not records and profits:
        if len(profits) != 1:
            raise ValueError("同一文件有多个利润表工作表，请保留所需期间和范围的一张利润表。")
        selected = profits[0]
        if isinstance(selected, ValueError):
            raise selected
        return [selected]
    if not tables:
        label = "末级科目及本期借贷发生额" if ledger else "申报项目及本期申报金额"
        raise ReportTypeNotFound(f"找不到能识别的表头。需要包含{label}。")
    return records
