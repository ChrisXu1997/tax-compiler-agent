"""Normalize the monetary basis declared by accounting reports."""

from collections.abc import Iterable
import re

from .periods import clean

CURRENCY = "币别"
BASE_CURRENCY = "记账本位币"
AMOUNT_UNIT = "金额单位"
MONEY_COLUMNS = {
    CURRENCY: ("币种", "货币"),
    BASE_CURRENCY: ("本位币币别", "本位币币种", "本位币"),
    AMOUNT_UNIT: (),
}
_HEADER_KEYS = {label: key for key, aliases in MONEY_COLUMNS.items() for label in (key, *aliases)}
_HEADER_KEYS["单位"] = AMOUNT_UNIT
_LABELS = "|".join(sorted(_HEADER_KEYS, key=len, reverse=True))
_TRAILING_LABELS = rf"{_LABELS}|编制单位|报告期|报表所属期|会计期间|所属期间|所属期|报表日期"
_INLINE = re.compile(
    rf"(?<![\w])({_LABELS})\s*"
    rf"(?:[:=]\s*(.*?)(?=\s*(?:{_TRAILING_LABELS})\s*[:=(]|[,，;；]|$)|\(([^()]+)\))"
)
_BARE_UNIT = re.compile(r"(?<![\w])金额单位\s*((?:人民币)?\s*(?:百元|千元|万元|元))(?![\w])")
_UNIT_QUALIFIER = re.compile(r"\((?:列至角分|保留两位小数)\)$")
_CNY = re.compile(r"人民币(?:元|\((?:CNY|RMB)\)|CNY|RMB)?|(?:CNY|RMB)(?:\(人民币\))?")
_BASE_TOTAL = {"综合本位币", "本位币合计", "本位币汇总"}
_CNY_TOTAL = {"人民币合计", "人民币汇总", "综合本位币(人民币)", "综合本位币(CNY)"}
_BASE_AMOUNT = {"本位币", "本币"}
_ALL_CURRENCIES = {"所有币别", "全部币别", "所有币种", "全部币种"}
_UNITS = {"元": 0, "百元": 2, "千元": 3, "万元": 4}


def money_header(rows: Iterable[Iterable]) -> dict[str, tuple[str, ...]]:
    values: dict[str, set[str]] = {}

    def capture(label: str, value: str) -> None:
        if _HEADER_KEYS[label] == AMOUNT_UNIT:
            value = _UNIT_QUALIFIER.sub("", clean(value))
        if not value or (label == "单位" and _word(value).removeprefix("人民币") not in _UNITS):
            return
        values.setdefault(_HEADER_KEYS[label], set()).add(value)

    for row in rows:
        cells = [clean(cell) for cell in row]
        for index, cell in enumerate(cells):
            if cell in _HEADER_KEYS and index + 1 < len(cells) and cells[index + 1] not in _HEADER_KEYS:
                capture(cell, cells[index + 1])
            for match in _INLINE.finditer(cell):
                capture(match[1], match[2] or match[3] or "")
            for match in _BARE_UNIT.finditer(cell):
                capture(AMOUNT_UNIT, match[1])
    return {key: tuple(sorted(entries)) for key, entries in values.items()}


def _word(value: object) -> str:
    return re.sub(r"\s+", "", clean(value)).upper()


def _values(rows: list[dict], field: str) -> set[str]:
    return {_word(row.get(field)) for row in rows} - {""}


def reporting_yuan_shift(
    base_labels: Iterable[str], currency_labels: Iterable[str], amount_units: Iterable[str], *,
    report: str, has_currency_totals: bool = False,
) -> int:
    bases = {"人民币" if _CNY.fullmatch(word) else word for value in base_labels if (word := _word(value))}
    if len(bases) > 1:
        raise ValueError(f"{report}声明了不同的记账本位币，请按账簿分别导出。")
    base = next(iter(bases), "")
    currencies = {_word(value) for value in currency_labels} - {""}
    unit_labels = {_UNIT_QUALIFIER.sub("", _word(value)) for value in amount_units} - {""}
    yuan_units = any(label.startswith("人民币") for label in unit_labels)
    yuan_base = base == "人民币" or (not base and yuan_units)
    accepted = _CNY_TOTAL | (_BASE_TOTAL | _BASE_AMOUNT if yuan_base else set())
    if has_currency_totals:
        accepted |= _ALL_CURRENCIES
    if any(currency not in accepted and not _CNY.fullmatch(currency) for currency in currencies):
        raise ValueError(f"无法核实{report}的人民币口径，请保留人民币币别或明确的人民币记账本位币声明。")
    if base and base != "人民币" and not currencies and not yuan_units:
        raise ValueError(f"记账本位币为外币，请导出已折算为人民币的{report}。")
    units = {label.removeprefix("人民币") for label in unit_labels}
    if not units <= _UNITS.keys() or len(units) > 1:
        raise ValueError(f"{report}金额单位不一致或无法识别，请使用统一的人民币元、百元、千元或万元。")
    return _UNITS[next(iter(units), "元")]


def yuan_inputs(rows: list[dict], *, native: bool) -> tuple[list[dict], int]:
    """Select the complete RMB basis without applying currency conversion."""
    header = {key: {_word(value) for row in rows for value in row.get("_ledger_money", {}).get(key, ())} - {""}
              for key in MONEY_COLUMNS} if native else {}
    base_labels = _values(rows, BASE_CURRENCY) | header.get(BASE_CURRENCY, set())
    scopes = header.get(CURRENCY, set())
    local_total = _BASE_TOTAL | _CNY_TOTAL
    if any(value not in local_total | _BASE_AMOUNT | _ALL_CURRENCIES and not _CNY.fullmatch(value)
           for value in scopes):
        raise ValueError("余额表使用了非人民币币别，请导出已折算为人民币的科目余额表。")
    grouped = [row for row in rows if _word(row.get(CURRENCY)) in local_total]
    if grouped:
        if {clean(row["科目编码"]) for row in grouped} != {clean(row["科目编码"]) for row in rows}:
            raise ValueError("部分科目缺少人民币汇总行，请导出完整的人民币余额表。")
        rows = grouped
    currencies = _values(rows, CURRENCY) | scopes
    unit_labels = _values(rows, AMOUNT_UNIT) | header.get(AMOUNT_UNIT, set())
    shift = reporting_yuan_shift(base_labels, currencies, unit_labels, report="余额表", has_currency_totals=bool(grouped))
    return rows, shift
