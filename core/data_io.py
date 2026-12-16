"""Read accounting tables and tax filings, and write Excel/JSON interchange files."""

from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, replace
from decimal import Decimal
import csv
from io import BytesIO, StringIO
import json
from pathlib import Path, PurePosixPath
import re
from stat import S_ISLNK
from tempfile import NamedTemporaryFile
from typing import TypeVar
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED, ZIP_STORED
from zlib import error as CompressionError

from defusedxml.common import DefusedXmlException
import pandas as pd
from openpyxl.utils.exceptions import InvalidFileException
from xlrd import XLRDError

from .auxiliary_reports import AuxiliaryFinancialReports
from .excel_import import (
    ACCOUNT_LEVEL, AUXILIARY_DETAIL, LEDGER_COLUMNS, LEDGER_SHEET, MAX_BATCH_PERIODS, MAX_EXPANDED_BYTES,
    MAX_ROWS, OPENING_COLUMNS, PARENT_ACCOUNT,
    RETURN_COLUMNS, RETURN_SHEETS, TEXT_DELIMITERS,
    _open_sheets, read_tabular,
)
from .ledger_money import yuan_inputs
from .pdf_import import read_pdf_financial, read_pdf_return
from .periods import clean, explicit_month
from .schema import (
    ACCOUNT_PATTERN, DUE_FIELDS, FORM_BY_KEY, OFFICIAL_LAYOUTS, PERIOD_PATTERN, PROFIT_REVENUE, PROFIT_REVENUE_LABEL,
    PROFIT_SOURCE, Account, Ledger, ReportTypeNotFound, Return, SourceKind,
    field_tax, is_vat_credit_balance, merge_returns, parse_amount,
)
from .taxpayer import (
    TAXPAYER_ALIASES, TAXPAYER_COLUMN, TAXPAYER_NAME_ALIASES, TAXPAYER_NAME_COLUMN,
    filing_identity, same_taxpayer, taxpayer_fingerprint,
)

MAX_FILE_BYTES = 10 * 1024 * 1024
MAX_NAME = 160
MAX_ARCHIVE_ENTRIES = 128
TABULAR_SUFFIXES = (".xlsx", ".xls", *TEXT_DELIMITERS)
REPORT_SUFFIXES = (*TABULAR_SUFFIXES, ".json", ".pdf")
CHINESE_LEVELS = {label: index for index, label in enumerate("一二三四五六七八九十", start=1)}
AUXILIARY_TOTAL_MARKERS = {"合计", "小计", "总计", "科目合计", "科目小计", "科目总计"}
_Report = TypeVar("_Report", Ledger, Return)


@dataclass(frozen=True)
class _LedgerRow:
    account: Account
    parent: str | None
    level: int | None
    cached_movements: bool
    opening: Decimal | None


def atomic_write(path: Path, content: str | bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile(dir=path.parent, delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(content.encode("utf-8") if isinstance(content, str) else content)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def read_path(path: Path) -> bytes:
    with path.open("rb") as stream:
        data = stream.read(MAX_FILE_BYTES + 1)
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("文件大小超过 10 MiB。")
    return data


_NOTE_SUFFIXES = ('.txt', '.md')


def _workbook_size(label: str, data: bytes) -> int:
    try:
        with ZipFile(BytesIO(data)) as workbook:
            parts = workbook.infolist()
            if any(item.flag_bits & 1 or item.compress_type not in {ZIP_STORED, ZIP_DEFLATED} for item in parts):
                raise ValueError(f"{label} 已加密或压缩方式不受支持。")
            return sum(item.file_size for item in parts)
    except BadZipFile as exc:
        raise ValueError(f"{label} 无法读取为 Excel 工作簿。") from exc


@dataclass
class _UploadBudget:
    report_bytes: int = 0
    workbook_bytes: int = 0

    def add_reports(self, name: str, size: int) -> None:
        self.report_bytes += size
        if self.report_bytes > MAX_EXPANDED_BYTES:
            raise ValueError(f"{name} 的报表解压后总大小超过 64 MiB，请分批导入。")

    def add_workbook(self, name: str, size: int) -> None:
        self.workbook_bytes += size
        if self.workbook_bytes > MAX_EXPANDED_BYTES:
            raise ValueError(f"{name} 中 Excel 工作簿解压后总大小超过 64 MiB，请分批导入。")


def _archive_reports(name: str, data: bytes, *, mixed_budget: _UploadBudget | None = None,
                     ) -> Iterator[tuple[PurePosixPath, bytes]]:
    """Read a batch archive without creating files or taking paths from the archive."""
    if len(data) > MAX_FILE_BYTES:
        raise ValueError(f"{name} 超过 10 MiB。")
    try:
        with ZipFile(BytesIO(data)) as archive:
            entries = archive.infolist()
            if len(entries) > MAX_ARCHIVE_ENTRIES:
                raise ValueError(f"{name} 包含超过 {MAX_ARCHIVE_ENTRIES} 个条目，请分批导入。")
            files = []
            seen = set()
            for entry in entries:
                raw = entry.filename.replace("\\", "/")
                path = PurePosixPath(raw)
                if (path.is_absolute() or ".." in path.parts or ":" in raw or not raw.isprintable()
                        or S_ISLNK(entry.external_attr >> 16)):
                    raise ValueError(f"{name} 含无效的 ZIP 路径或链接。")
                if (entry.is_dir() or "__MACOSX" in path.parts
                        or path.name.lower() in {".ds_store", "thumbs.db", "desktop.ini"}):
                    continue
                key = path.as_posix().casefold()
                if key in seen:
                    raise ValueError(f"{name} 含重名报表：{path}。")
                seen.add(key)
                if path.suffix.lower() not in REPORT_SUFFIXES and not (
                        mixed_budget is not None and path.suffix.lower() in _NOTE_SUFFIXES):
                    raise ValueError(f"{name} 的 {path} 格式不受支持。请仅打包原始报表。")
                if entry.flag_bits & 1 or entry.compress_type not in {ZIP_STORED, ZIP_DEFLATED}:
                    raise ValueError(f"{name} 的 {path} 已加密或压缩方式不受支持。")
                if entry.file_size > MAX_FILE_BYTES:
                    raise ValueError(f"{name} 的 {path} 超过 10 MiB。")
                files.append((path, entry))
            if not files:
                raise ValueError(f"{name} 未包含可导入报表。")
            budget = mixed_budget if mixed_budget is not None else _UploadBudget()
            budget.add_reports(name, sum(entry.file_size for _, entry in files))
            for path, entry in files:
                with archive.open(entry) as stream:
                    contents = stream.read(MAX_FILE_BYTES + 1)
                if len(contents) > MAX_FILE_BYTES:
                    raise ValueError(f"{name} 的 {path} 超过 10 MiB。")
                if path.suffix.lower() == ".xlsx":
                    budget.add_workbook(name, _workbook_size(f"{name} 的 {path}", contents))
                yield path, contents
    except (BadZipFile, CompressionError, OSError, UnicodeError) as exc:
        raise ValueError(f"{name} 的压缩包或其中的 Excel 工作簿损坏，请重新导出。") from exc


def _records(name: str, data: bytes, *, ledger: bool, batch: bool = False,
             separate_sources: bool = False, auxiliary_sections: list[str] | None = None) -> list:
    try:
        if len(data) > MAX_FILE_BYTES:
            raise ValueError("文件大小超过 10 MiB。")
        suffix = Path(name).suffix.lower()
        if suffix == ".json":
            records = json.loads(data.decode("utf-8-sig"), parse_float=Decimal)
            own_hint = {"科目编码", "科目名称"} if ledger else {"栏位编码", "税种"}
            other_columns = set(RETURN_COLUMNS if ledger else LEDGER_COLUMNS)
            if isinstance(records, list) and records and all(
                isinstance(row, dict) and other_columns <= row.keys() and not own_hint & row.keys()
                for row in records
            ):
                raise ReportTypeNotFound("JSON 内容属于另一种报表类型。")
        elif suffix in TABULAR_SUFFIXES:
            records = read_tabular(name, data, ledger=ledger, batch=batch, separate_sources=separate_sources,
                                   auxiliary_sections=auxiliary_sections)
        elif suffix == ".pdf":
            records = (read_pdf_financial(name, data, batch=batch, separate_sources=separate_sources,
                                          auxiliary_pages=auxiliary_sections) if ledger
                       else read_pdf_return(name, data, batch=batch))
        else:
            raise ValueError(f"支持 {'、'.join(REPORT_SUFFIXES)} 格式的报表。")
        limit = MAX_ROWS * MAX_BATCH_PERIODS if batch else MAX_ROWS
        if not isinstance(records, list) or not 0 < len(records) <= limit:
            raise ValueError(f"记录数须介于 1 与 {limit} 之间。")
        columns = set(LEDGER_COLUMNS if ledger else RETURN_COLUMNS)
        if any(not isinstance(row, dict) or not columns <= row.keys() for row in records):
            raise ValueError("记录缺少模板必填字段。")
        return records
    except AuxiliaryFinancialReports:
        raise
    except ReportTypeNotFound as exc:
        raise ReportTypeNotFound(f"{name} 无法读取或格式有误。{exc}") from exc
    except (ValueError, BadZipFile, InvalidFileException, KeyError, RecursionError,
            ParseError, DefusedXmlException, XLRDError) as exc:
        raise ValueError(f"{name} 无法读取或格式有误。{exc}") from exc


def _text(value: object, field: str, pattern: str | None = None, limit: int = MAX_NAME) -> str:
    if not isinstance(value, str) or not value.strip() or len(value) > limit:
        raise ValueError(f"“{field}”须为有效文本。")
    value = value.strip()
    if pattern and not re.fullmatch(pattern, value):
        raise ValueError(f"“{field}”格式无效。")
    return value


def _account_level(value: object) -> int | None:
    label = clean(value)
    if not label:
        return None
    label = label.removeprefix("第").removesuffix("级")
    if label in CHINESE_LEVELS:
        return CHINESE_LEVELS[label]
    if match := re.fullmatch(r"([1-9][0-9]?)(?:\.0+)?", label):
        return int(match[1])
    raise ValueError("科目级次须为正整数或明确的中文级次。")


def _parent_by_level(code: str, accounts: dict[str, Account], levels: dict[str, int]) -> str:
    if not levels or "." in code:
        return ""
    level = levels.get(code)
    if level == 1:
        return ""
    prefixes = [code[:end] for end in range(1, len(code)) if code[:end] in accounts]
    if not prefixes:
        return ""
    if level is None:
        raise ValueError(f"科目 {code} 与其他科目有编码前缀重合，且缺少科目级次。")
    parents = [prefix for prefix in prefixes if levels.get(prefix) == level - 1]
    if len(parents) == 1:
        return parents[0]
    if parents or any(levels.get(prefix, 0) < level for prefix in prefixes):
        raise ValueError(f"科目 {code} 的级次及编码无法确定唯一上一级，请补齐上级科目编码或导出末级明细。")
    return ""


def _movements_match(total: Account, details: list[Account]) -> bool:
    return total.debit == sum(row.debit for row in details) and total.credit == sum(row.credit for row in details)


def _account_total(code: str, entries: dict[str | None, _LedgerRow]) -> _LedgerRow:
    total = entries.get(None)
    if total is None:
        raise ValueError(f"科目 {code} 仅有辅助核算明细，缺少可核对的科目合计行。")
    details = [row for key, row in entries.items() if key is not None]
    if any(row.cached_movements for row in details):
        raise ValueError(f"科目 {code} 的辅助核算明细发生额须为数值。")
    if any((row.account.name and row.account.name != total.account.name)
           or (row.parent is not None and row.parent != total.parent)
           or (row.level is not None and row.level != total.level) for row in details):
        raise ValueError(f"科目 {code} 的辅助明细与科目合计的名称或级次信息冲突。")
    if details and not _movements_match(total.account, [row.account for row in details]):
        raise ValueError(f"科目 {code} 的辅助明细借贷发生额与科目合计不符。")
    return total


def _leaf_accounts(
    accounts: dict[str, Account], declared_parents: dict[str, str], levels: dict[str, int],
    unchecked_formulas: set[str],
) -> dict[str, Account]:
    """Verify parent totals before removing them from the tax inputs."""
    parents: dict[str, str] = {}
    children: dict[str, list[Account]] = {}
    for code, account in accounts.items():
        parent = code.rpartition(".")[0]
        while parent and parent not in accounts:
            parent = parent.rpartition(".")[0]
        if declared := declared_parents.get(code):
            if declared not in accounts:
                raise ValueError(f"科目 {code} 声明的上级科目 {declared} 不在本期余额表中。")
            if parent and parent != declared:
                raise ValueError(f"科目 {code} 的上级科目 {declared} 与编码层级 {parent} 冲突。")
            parent = declared
        elif not parent:
            parent = _parent_by_level(code, accounts, levels)
        if parent:
            if parent in levels and code in levels and levels[parent] >= levels[code]:
                raise ValueError(f"科目 {code} 与上级科目 {parent} 的级次冲突。")
            parents[code] = parent
            children.setdefault(parent, []).append(account)
    checked: set[str] = set()
    for origin in parents:
        chain: set[str] = set()
        code = origin
        while code in parents and code not in checked:
            if code in chain:
                raise ValueError(f"科目 {code} 的上级科目关系存在循环。")
            chain.add(code)
            code = parents[code]
        checked.update(chain)
    for code, direct in children.items():
        if not _movements_match(accounts[code], direct):
            raise ValueError(f"父级科目 {code} 与下级发生额不符，请使用末级明细重新导出。")
    if uncovered := unchecked_formulas - children.keys():
        first = min(uncovered)
        raise ValueError(f"科目 {first} 的发生额公式缺少可独立核对的明细，请导出数值。")
    return {code: account for code, account in accounts.items() if code not in children}


def _rows_by_period(name: str, rows: list[dict], *, batch: bool) -> dict[str, list[dict]]:
    groups: dict[str, list[dict]] = {}
    for index, row in enumerate(rows, start=1):
        try:
            raw_period = row["期间"]
            period = explicit_month(raw_period) or _text(raw_period, "期间", PERIOD_PATTERN)
        except ValueError as exc:
            raise ValueError(f"{name} 第 {index} 条记录。{exc}") from exc
        group = groups.setdefault(period, [])
        if len(group) >= MAX_ROWS:
            raise ValueError(f"{name} 的 {period} 明细超过 {MAX_ROWS} 行。")
        group.append(row)
    if not batch and len(groups) != 1:
        raise ValueError(f"{name} 必须只包含一个月度或季度。")
    if len(groups) > MAX_BATCH_PERIODS:
        raise ValueError(f"{name} 包含超过 {MAX_BATCH_PERIODS} 个期间，请分批导入。")
    return groups


def _declared_taxpayer(rows: list[dict], *, native: bool) -> str | None:
    fields = (TAXPAYER_COLUMN,) if native else (TAXPAYER_COLUMN, *TAXPAYER_ALIASES)
    fingerprints = (taxpayer_fingerprint(row[field]) for row in rows for field in fields if field in row)
    if not native:
        return same_taxpayer(fingerprints)
    return same_taxpayer((*fingerprints, *(row.get("_taxpayer") for row in rows)))


def _opening_balance(row: dict, decimal_shift: int) -> Decimal | None:
    if not all(key in row for key in OPENING_COLUMNS):
        return None
    values = [row[key] if clean(row[key]) not in {"", "-", "—"} else None for key in OPENING_COLUMNS]
    if all(value is None for value in values):
        return None
    try:
        debit, credit = (parse_amount(value if value is not None else 0, decimal_shift=decimal_shift)
                         for value in values)
    except ValueError:
        # Optional evidence can be unavailable even when movement inputs are valid.
        return None
    return debit if debit >= 0 and credit == 0 else None


def _parse_ledger_rows(name: str, period: str, rows: list[dict], *, native: bool) -> Ledger:
    taxpayer = _declared_taxpayer(rows, native=native)
    identifiers = (TAXPAYER_COLUMN,) if native else (TAXPAYER_COLUMN, *TAXPAYER_ALIASES)
    name_fields = (TAXPAYER_NAME_COLUMN,) if native else (TAXPAYER_NAME_COLUMN, *TAXPAYER_NAME_ALIASES)
    headers = {item for row in rows if (item := row.get("_taxpayer_identity")) is not None} if native else set()
    identity = filing_identity(
        [*(row.get(key) for row in rows for key in identifiers), *(header.number for header in headers)],
        [*(row.get(key) for row in rows for key in name_fields), *(header.name for header in headers)],
    )
    if native and any(row.get("_profit") for row in rows):
        if len(rows) != 1:
            raise ValueError(f"{name} 的 {period} 有多份利润表，请每期保留一份。")
        row = rows[0]
        revenue = parse_amount(row["本期贷方发生额"])
        return Ledger(period, {PROFIT_REVENUE: Account(PROFIT_REVENUE, PROFIT_REVENUE_LABEL, Decimal(0), revenue)},
                      source_kind=PROFIT_SOURCE, cumulative=row["_cumulative"], taxpayer=taxpayer,
                      taxpayer_identity=identity)
    try:
        rows, decimal_shift = yuan_inputs(rows, native=native)
    except ValueError as exc:
        raise ValueError(f"{name} 的 {period}。{exc}") from exc
    grouped: dict[str, dict[str | None, _LedgerRow]] = {}
    for index, row in enumerate(rows, start=1):
        try:
            code = _text(row["科目编码"], "科目编码", ACCOUNT_PATTERN, 48)
            dimension: str | None = clean(row.get(AUXILIARY_DETAIL))
            if dimension and dimension not in AUXILIARY_TOTAL_MARKERS:
                dimension = _text(dimension, AUXILIARY_DETAIL)
            else:
                dimension = None
            entries = grouped.setdefault(code, {})
            if dimension in entries:
                if dimension is not None:
                    raise ValueError(f"科目 {code} 的辅助核算明细标识重复。")
                raise ValueError(f"科目编码 {code} 重复。")
            parent = row.get(PARENT_ACCOUNT)
            parent = _text(parent, PARENT_ACCOUNT, ACCOUNT_PATTERN, 48) if parent not in (None, "") else None
            level = _account_level(row.get(ACCOUNT_LEVEL))
            label = row["科目名称"]
            label = "" if dimension is not None and label in ("", None) else _text(label, "科目名称")
            debit = parse_amount(row["本期借方发生额"], decimal_shift=decimal_shift)
            credit = parse_amount(row["本期贷方发生额"], decimal_shift=decimal_shift)
            account = Account(code, label, debit, credit)
            opening = (_opening_balance(row, decimal_shift)
                       if dimension is None and is_vat_credit_balance(code, label) else None)
            entries[dimension] = _LedgerRow(account, parent, level, native and bool(row.get("_cached_movements")), opening)
        except ValueError as exc:
            raise ValueError(f"{name} 的 {period} 第 {index} 条记录。{exc}") from exc
    cumulative = native and bool(rows[0].get("_cumulative"))
    if native and any(bool(row.get("_cumulative")) != cumulative for row in rows):
        raise ValueError(f"{name} 的 {period} 同时包含本期和累计发生额，请使用同一种口径。")
    try:
        totals = {code: _account_total(code, entries) for code, entries in grouped.items()}
        leaves = _leaf_accounts(
            {code: row.account for code, row in totals.items()},
            {code: row.parent for code, row in totals.items() if row.parent is not None},
            {code: row.level for code, row in totals.items() if row.level is not None},
            {code for code, row in totals.items() if row.cached_movements and len(grouped[code]) == 1},
        )
    except ValueError as exc:
        raise ValueError(f"{name} 的 {period}。{exc}") from exc
    opening_balances = {code: value for code in leaves if len(grouped[code]) == 1
                        and (value := totals[code].opening) is not None}
    return Ledger(period, leaves, cumulative=cumulative, taxpayer=taxpayer, taxpayer_identity=identity,
                  opening_balances=opening_balances)


def _parse_ledgers(name: str, data: bytes, *, batch: bool, separate_sources: bool = False,
                   auxiliary_sections: list[str] | None = None) -> list[Ledger]:
    rows = _records(name, data, ledger=True, batch=batch, separate_sources=separate_sources,
                    auxiliary_sections=auxiliary_sections)
    native = Path(name).suffix.lower() != ".json"
    by_profit: dict[bool, list[dict]] = {}
    for row in rows:
        separate_profit = separate_sources and native and bool(row.get("_profit"))
        by_profit.setdefault(separate_profit, []).append(row)
    ledgers = [_parse_ledger_rows(name, period, records, native=native)
               for source in by_profit.values()
               for period, records in _rows_by_period(name, source, batch=batch).items()]
    return _sorted_archive_batch(name, ledgers)


def parse_ledger(name: str, data: bytes) -> Ledger:
    return _parse_ledgers(name, data, batch=False)[0]


_LedgerKey = tuple[str, SourceKind | None]


def _add_ledger_export(ledgers: dict[_LedgerKey, Ledger], ledger: Ledger, *, separate_sources: bool) -> None:
    key = (ledger.period, ledger.source_kind if separate_sources else None)
    prior = ledgers.get(key)
    if prior is None:
        ledgers[key] = ledger
        return
    taxpayer = same_taxpayer((prior.taxpayer, ledger.taxpayer))
    opening_conflict = any(prior.opening_balances[code] != ledger.opening_balances[code]
                           for code in prior.opening_balances.keys() & ledger.opening_balances.keys())
    if opening_conflict or prior != replace(ledger, taxpayer=prior.taxpayer, opening_balances=prior.opening_balances):
        raise ValueError(f"{ledger.period} 有多个余额表或利润表，科目、金额或期间口径不一致。请保留正确版本。")
    identities = [item for item in (prior.taxpayer_identity, ledger.taxpayer_identity) if item is not None]
    names = {item.name for item in identities if item.name is not None}
    if len(names) > 1:
        raise ValueError(f"{ledger.period} 的两份账表纳税人名称不一致，请核对报表归属。")
    identity = filing_identity((item.number for item in identities), names)
    ledgers[key] = replace(prior, taxpayer=taxpayer, taxpayer_identity=identity,
                           opening_balances=prior.opening_balances | ledger.opening_balances)


def _notice_auxiliary(auxiliary: list[str], notice: Callable[[str], object] | None) -> None:
    if notice is not None and auxiliary:
        notice("已识别的辅助财务报表（仅供参考）\n" + "\n".join(auxiliary))


def _parse_financial_document(name: str, data: bytes, label: str, auxiliary: list[str], *,
                              separate_sources: bool) -> list[Ledger]:
    sections: list[str] = []
    try:
        ledgers = _parse_ledgers(name, data, batch=True, separate_sources=separate_sources, auxiliary_sections=sections)
    except AuxiliaryFinancialReports as exc:
        auxiliary.append(f"{label} · {'、'.join(exc.kinds)}")
        return []
    auxiliary.extend(f"{label} · {section}" for section in sections)
    return ledgers


def _financial_exports(name: str, data: bytes, *, separate_sources: bool, auxiliary: list[str]) -> list[Ledger]:
    if Path(name).suffix.lower() != ".zip":
        return _parse_financial_document(name, data, name, auxiliary, separate_sources=separate_sources)
    ledgers: dict[_LedgerKey, Ledger] = {}
    for path, contents in _archive_reports(name, data):
        try:
            for ledger in _parse_financial_document(path.name, contents, f"{name}/{path}", auxiliary,
                                                    separate_sources=separate_sources):
                _add_ledger_export(ledgers, ledger, separate_sources=separate_sources)
        except ValueError as exc:
            raise ValueError(f"{name} 中的 {path}。{exc}") from exc
    return _sorted_archive_batch(name, ledgers.values())


def _check_financial_exports(has_ledgers: bool, auxiliary: list[str], notice: Callable[[str], object] | None) -> None:
    if auxiliary and not has_ledgers:
        raise ValueError("上传资料只有辅助财务报表。请同时上传科目余额表或利润表（单体），报表须属于申报主体。\n" + "\n".join(auxiliary))
    _notice_auxiliary(auxiliary, notice)


def parse_ledgers(name: str, data: bytes, *, separate_sources: bool = False,
                  notice: Callable[[str], object] | None = None) -> list[Ledger]:
    auxiliary = []
    ledgers = _financial_exports(name, data, separate_sources=separate_sources, auxiliary=auxiliary)
    _check_financial_exports(bool(ledgers), auxiliary, notice)
    return ledgers


def parse_ledger_uploads(files: Iterable[tuple[str, bytes]], *, separate_sources: bool = False,
                         notice: Callable[[str], object] | None = None) -> list[Ledger]:
    ledgers: dict[_LedgerKey, Ledger] = {}
    auxiliary = []
    for name, data in files:
        parsed = _financial_exports(name, data, separate_sources=separate_sources, auxiliary=auxiliary)
        try:
            for ledger in parsed:
                _add_ledger_export(ledgers, ledger, separate_sources=separate_sources)
        except ValueError as exc:
            raise ValueError(f"{name}。{exc}") from exc
    _check_financial_exports(bool(ledgers), auxiliary, notice)
    return sorted(ledgers.values(), key=lambda ledger: (ledger.period, ledger.source_kind))


def _parse_return_rows(name: str, period: str, rows: list[dict], *, embedded_layouts: bool) -> Return:
    taxpayer = _declared_taxpayer(rows, native=embedded_layouts)
    by_layout: dict[str, Return] = {}
    for index, row in enumerate(rows, start=1):
        try:
            key = _text(row["栏位编码"], "栏位编码", r"[a-z][a-z0-9_]*", 64)
            tax = _text(row["税种"], "税种")
            _text(row["栏位名称"], "栏位名称")
            layout = row.get("_source_layout", "") if embedded_layouts else ""
            source = by_layout.setdefault(layout, Return(
                period, {}, frozenset({layout}) if layout in OFFICIAL_LAYOUTS else frozenset(), taxpayer=taxpayer,
            ))
            if key in source.amounts:
                raise ValueError(f"栏位编码 {key} 重复。")
            if key in FORM_BY_KEY and (FORM_BY_KEY[key].tax != tax or FORM_BY_KEY[key].audit):
                raise ValueError(f"栏位编码 {key} 与税种或申报模板不符。")
            source.amounts[key] = parse_amount(row["申报金额"])
            source.tax_by_field[key] = tax
        except ValueError as exc:
            raise ValueError(f"{name} 的 {period} 第 {index} 条记录。{exc}") from exc
    sources = iter(by_layout.values())
    combined = next(sources)
    for source in sources:
        combined = merge_returns(combined, source)
    return combined


def _returns_from_records(name: str, rows: list[dict], *, batch: bool) -> list[Return]:
    groups = _rows_by_period(name, rows, batch=batch)
    native = Path(name).suffix.lower() != '.json'
    return [_parse_return_rows(name, period, groups[period], embedded_layouts=native)
            for period in sorted(groups)]


def _parse_returns(name: str, data: bytes, *, batch: bool) -> list[Return]:
    rows = _records(name, data, ledger=False, batch=batch)
    return _returns_from_records(name, rows, batch=batch)


def parse_return(name: str, data: bytes) -> Return:
    return _parse_returns(name, data, batch=False)[0]


def merge_imported_return(prior: Return, form: Return) -> Return:
    """Deduplicate overlapping flat exports in the automatic inbox only."""
    if prior.period != form.period:
        raise ValueError('只能合并同一所属期的申报资料。')
    taxpayer = same_taxpayer((prior.taxpayer, form.taxpayer))
    if not prior.source_layouts and not form.source_layouts:
        for key in prior.amounts.keys() & form.amounts.keys():
            if (prior.amounts[key] != form.amounts[key] or
                    prior.tax_by_field.get(key) != form.tax_by_field.get(key)):
                raise ValueError(f'{form.period} 已申报栏位 {key} 重复且金额或税种冲突。')
        return replace(prior, amounts=prior.amounts | form.amounts,
                       tax_by_field=prior.tax_by_field | form.tax_by_field, taxpayer=taxpayer)
    if (form.source_layouts <= prior.source_layouts and form.amounts.items() <= prior.amounts.items()
            and form.tax_by_field.items() <= prior.tax_by_field.items()):
        return replace(prior, taxpayer=taxpayer)
    return merge_returns(prior, form)


class _ReturnExports:
    def __init__(self) -> None:
        self.forms: dict[str, Return] = {}
        self._originals: dict[str, list[Return]] = {}

    def add(self, form: Return) -> None:
        period = form.period
        prior = self.forms.get(period)
        originals = self._originals.setdefault(period, [])
        if prior is None:
            self.forms[period] = form
        else:
            taxpayer = same_taxpayer((prior.taxpayer, form.taxpayer))
            if any(replace(form, taxpayer=item.taxpayer) == item for item in (prior, *originals)):
                self.forms[period] = replace(prior, taxpayer=taxpayer)
                return
            self.forms[period] = merge_returns(prior, form)
        originals.append(form)


def parse_returns(name: str, data: bytes) -> list[Return]:
    if Path(name).suffix.lower() != ".zip":
        return _parse_returns(name, data, batch=True)
    exports = _ReturnExports()
    for path, contents in _archive_reports(name, data):
        try:
            for form in _parse_returns(path.name, contents, batch=True):
                exports.add(form)
        except ValueError as exc:
            raise ValueError(f"{name} 中的 {path}。{exc}") from exc
    return _sorted_archive_batch(name, exports.forms.values())


def parse_return_uploads(files: Iterable[tuple[str, bytes]]) -> list[Return]:
    exports = _ReturnExports()
    for name, data in files:
        parsed = parse_returns(name, data)
        try:
            for form in parsed:
                exports.add(form)
        except ValueError as exc:
            raise ValueError(f"{name}。{exc}") from exc
    return sorted(exports.forms.values(), key=lambda form: form.period)


def _sorted_archive_batch(name: str, records: Iterable[_Report]) -> list[_Report]:
    ordered = sorted(records, key=lambda item: item.period)
    if len({item.period for item in ordered}) > MAX_BATCH_PERIODS:
        raise ValueError(f"{name} 包含超过 {MAX_BATCH_PERIODS} 个期间，请分批导入。")
    return ordered


def _mixed_json(name: str, data: bytes) -> tuple[list[Ledger], list[Return]]:
    # JSON exports are flat lists. Use complete column sets, not optional hints like 税种.
    try:
        rows = json.loads(data.decode('utf-8-sig'), parse_float=Decimal)
    except (ValueError, RecursionError) as exc:
        raise ValueError('JSON 无法读取。') from exc
    if isinstance(rows, dict) and {'lines', 'rule_digest'} <= rows.keys():
        raise ValueError('此文件是 TaxCompiler-Agent 的申报草稿，请上传已申报表。')
    if not isinstance(rows, list) or not 0 < len(rows) <= MAX_ROWS * MAX_BATCH_PERIODS:
        raise ValueError('JSON 须提供有效的账表或已申报税表明细。')
    ledger_columns, return_columns = set(LEDGER_COLUMNS), set(RETURN_COLUMNS)
    kind = None
    for row in rows:
        if not isinstance(row, dict):
            raise ValueError('JSON 须提供明细记录。')
        ledger, filed = ledger_columns <= row.keys(), return_columns <= row.keys()
        if ledger == filed or (kind is not None and kind != ledger):
            raise ValueError('JSON 缺少必填字段或报表类型不唯一。请分别导入账表和已申报税表。')
        kind = ledger
    if kind:
        groups = _rows_by_period(name, rows, batch=True)
        return [_parse_ledger_rows(name, p, group, native=False) for p, group in groups.items()], []
    return [], _returns_from_records(name, rows, batch=True)


def _custom_csv(name: str, data: bytes, rows: list[dict]) -> bytes:
    """Export only other taxes from an exact single-sheet interchange table.

    The standard reader has already validated periods, formulas and row limits. Recheck
    the original headers/widths and copy the original text, without alias inference.
    """
    if Path(name).suffix.lower() not in ('.xlsx', '.xls', '.csv'):
        raise ValueError('非内置税种须使用标准五列 Excel 或 CSV 明细。')
    with _open_sheets(name, data) as (sheets, _):
        if len(sheets) != 1:
            raise ValueError('非内置税种请单独导出为一张标准明细表。')
        sheet = sheets[0]
        if Path(name).suffix.lower() == '.csv':
            # The standard delimited reader pads rows; here even a missing amount
            # column must remain distinguishable from an explicit empty amount.
            raw = csv.reader(StringIO(sheet.text, newline=''), strict=True)
        else:
            if sheet.max_column not in (len(RETURN_COLUMNS), len(RETURN_COLUMNS) + 1):
                raise ValueError('自定义明细不能包含额外列。')
            raw = ([cell.value for cell in cells] for cells in sheet.iter_rows(max_col=sheet.max_column))
        header = tuple(str(value).strip() for value in next(raw, ()))
        if header not in (RETURN_COLUMNS, (*RETURN_COLUMNS, TAXPAYER_COLUMN)):
            raise ValueError('请使用首行为期间、税种、栏位编码、栏位名称、申报金额的明细，可在末列加纳税人识别号。')
        output = StringIO(newline='')
        writer = csv.writer(output)
        writer.writerow(header)
        records = iter(rows)
        for values in raw:
            if not any(clean(value) for value in values):
                continue
            row = next(records, None)
            if row is None or len(values) != len(header):
                raise ValueError('自定义明细的列数或记录数不符。')
            if row['税种'] in DUE_FIELDS:
                continue
            if row['栏位编码'] in FORM_BY_KEY:
                raise ValueError('内置栏位编码与税种不符。')
            if not all(clean(value) for value in values[:4]) or clean(values[1]) != row['税种']:
                raise ValueError('自定义明细的期间、税种、栏位编码和名称须明确。')
            writer.writerow([row['期间'], *values[1:]])
        if next(records, None) is not None:
            raise ValueError('自定义明细的记录数不符。')
    result = output.getvalue().encode('utf-8')
    if len(result) > MAX_FILE_BYTES:
        raise ValueError('自定义明细转换后超过 10 MiB。')
    return result


def _identify_reports(name: str, data: bytes, label: str, auxiliary: list[str], *,
                      mixed: bool = False, custom: list[tuple[str, bytes]] | None = None,
                      ) -> tuple[list[Ledger], list[Return], str | None]:
    if mixed and Path(name).suffix.lower() == '.json':
        financial, filed = _mixed_json(name, data)
        return financial, filed, None
    try:
        financial = _parse_financial_document(name, data, label, auxiliary, separate_sources=True)
    except ReportTypeNotFound:
        financial = []
    else:
        if not financial:
            return [], [], None  # Recognized auxiliary reports only.
    try:
        rows = _records(name, data, ledger=False, batch=True)
    except ReportTypeNotFound:
        if not financial:
            raise ValueError('未识别到科目余额表、利润表或已申报税表。') from None
        return financial, [], None
    fingerprint = None
    if mixed:
        # Only our official-layout parsers can produce extended detail codes.
        for row in rows:
            if row.get('_source_layout') not in OFFICIAL_LAYOUTS and row['税种'] in DUE_FIELDS:
                if row['栏位编码'] not in FORM_BY_KEY:
                    raise ValueError('已申报税表含未识别的内置栏位编码。')
        if any(row['税种'] not in DUE_FIELDS for row in rows):
            if custom is None:
                raise ValueError('税表含非内置税种，请启用自定义明细导入。')
            fingerprint = _declared_taxpayer(rows, native=True)
            custom.append((label + '.tax.csv', _custom_csv(name, data, rows)))
            rows = [row for row in rows if row['税种'] in DUE_FIELDS]
    return financial, _returns_from_records(name, rows, batch=True), fingerprint


def _mixed_files(files: Iterable[tuple[str, bytes]]) -> Iterator[tuple[str, str, bytes]]:
    budget = _UploadBudget()
    for name, data in files:
        suffix = Path(name).suffix.lower()
        if suffix == '.zip':
            for path, contents in _archive_reports(name, data, mixed_budget=budget):
                yield path.name, f'{name}/{path}', contents
            continue
        if len(data) > MAX_FILE_BYTES:
            raise ValueError(f'{name} 超过 10 MiB。')
        budget.add_reports(name, len(data))
        if suffix == '.xlsx':
            budget.add_workbook(name, _workbook_size(name, data))
        yield name, name, data


def parse_mixed_uploads(
    files: Iterable[tuple[str, bytes]], *, notice: Callable[[str], object] | None = None,
    custom: list[tuple[str, bytes]] | None = None,
) -> tuple[list[Ledger], list[Return], list[tuple[str, bytes]]]:
    """Classify loose and archived reports, preserving raw notes and optional .tax.csv files in input order."""
    ledgers: dict[_LedgerKey, Ledger] = {}
    forms: dict[str, Return] = {}
    auxiliary, notes, custom_files = [], [], []
    taxpayer = None
    for name, label, data in _mixed_files(files):
        if Path(name).suffix.lower() in _NOTE_SUFFIXES:
            notes.append((label, data))
            continue
        if custom is not None and name.lower().endswith('.tax.csv'):
            custom_files.append((label, data))
            continue
        try:
            financial, filed, fingerprint = _identify_reports(
                name, data, label, auxiliary, mixed=True, custom=custom_files if custom is not None else None,
            )
            taxpayer = same_taxpayer((taxpayer, fingerprint, *(item.taxpayer for item in financial + filed)))
            for ledger in financial:
                _add_ledger_export(ledgers, ledger, separate_sources=True)
            for form in filed:
                if any(field_tax(key) != tax or (not form.source_layouts and key not in FORM_BY_KEY)
                       for key, tax in form.tax_by_field.items()):
                    raise ValueError('已申报税表包含未识别的栏位或税种不一致。')
                prior = forms.get(form.period)
                forms[form.period] = merge_imported_return(prior, form) if prior else form
        except ValueError as exc:
            raise ValueError(f'{label}。{exc}') from exc
    if not (ledgers or forms or notes or custom_files) and auxiliary:
        _check_financial_exports(False, auxiliary, notice)
    financial = sorted(ledgers.values(), key=lambda item: (item.period, item.source_kind))
    filed = _sorted_archive_batch('上传资料', forms.values())
    _sorted_archive_batch('上传资料', financial)
    _notice_auxiliary(auxiliary, notice)
    if custom is not None:
        custom.extend(custom_files)
    return financial, filed, notes


def parse_history_bundle(
    name: str, data: bytes, *, notice: Callable[[str], object] | None = None,
) -> tuple[list[Ledger], list[Return]]:
    """Identify and pair historical accounting and filed tax reports in one ZIP."""
    if Path(name).suffix.lower() != ".zip":
        raise ValueError("历史资料包须为 ZIP 文件。")
    ledgers: dict[_LedgerKey, Ledger] = {}
    returns = _ReturnExports()
    auxiliary = []
    for path, contents in _archive_reports(name, data):
        try:
            financial, filed, _ = _identify_reports(path.name, contents, str(path), auxiliary)
            for ledger in financial:
                _add_ledger_export(ledgers, ledger, separate_sources=True)
            for form in filed:
                returns.add(form)
        except ValueError as exc:
            raise ValueError(f"{name} 中的 {path}。{exc}") from exc
    if not ledgers or not returns.forms:
        message = "历史资料包须同时包含科目余额表或利润表（单体），以及已申报税表。"
        if not ledgers and auxiliary:
            message += "\n已识别的辅助财务报表（仅供参考）\n" + "\n".join(auxiliary)
        raise ValueError(message)
    result = _sorted_archive_batch(name, ledgers.values()), _sorted_archive_batch(name, returns.forms.values())
    _notice_auxiliary(auxiliary, notice)
    return result


def write_tables(path: Path, sheets: dict[str, list[dict]], amount_columns: tuple[str, ...]) -> None:
    """Write a JSON sibling and an Excel workbook with amounts stored as numbers."""
    records = [row for rows in sheets.values() for row in rows]
    atomic_write(path.with_suffix(".json"), json.dumps(records, ensure_ascii=False, indent=2, default=str))
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet, rows in sheets.items():
            frame = pd.DataFrame(rows)
            for column in amount_columns:
                frame[column] = frame[column].astype(float)
            frame.to_excel(writer, sheet_name=sheet, index=False)
    atomic_write(path.with_suffix(".xlsx"), output.getvalue())
