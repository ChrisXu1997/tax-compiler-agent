"""Import the unified VAT main table issued under Announcement 2026 No. 24."""

from decimal import Decimal
import re

from .official_forms import TEMPLATE_AMOUNT_TOLERANCE, _amount, _column, _context, _label, _record, _row_code
from .periods import clean, row_period
from .schema import (
    UNIFIED_GENERAL_RATES, VAT, VAT_GENERAL_UNIFIED, VAT_INPUT_TRANSFER, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SMALL_UNIFIED,
    VAT_SMALL_THRESHOLD_LABEL, VAT_SMALL_THRESHOLD_SALES, VAT_SPECIAL_INVOICE_INPUT, money, unified_sales_rates,
)
from .vat_carry import VAT_CARRY_KEYS

UNIFIED_TITLE = "增值税及附加税费申报表主表"
BUSINESS_INFO_TITLE = "增值税及附加税费申报表业务信息表"
INPUT_APPENDIX_SHEET = "附列资料（二）"
INPUT_APPENDIX_TITLE = "增值税及附加税费申报表附列资料（二）"
INPUT_APPENDIX_CAPTION = "本期进项情况明细表"
INPUT_APPENDIX_TOTALS = {"2A00": ("0B02", "2C01"), "2B00": ("0B04", "2C02")}
INPUT_APPENDIX_CELLS = {
    "2A00": ("本期申报抵扣进项税额合计", 3), "2A01": ("增值税专用发票", 3),
    "2B00": ("本期进项税额转出额合计", 2),
    "2C01": ("本期即征即退项目进项税额", 2), "2C02": ("本期即征即退项目进项税额转出", 2),
}
GENERAL_CURRENT = "一般项目本期数"
REFUND_CURRENT = "即征即退项目本期数"
MIN_UNIFIED_YEAR = 2026
CHECKMARK = re.compile(r"(?:[☑✓✔√]|[\[【]\s*[xX]\s*[\]】])\s*(一般纳税人|小规模纳税人)")
TYPE_BY_NAME = {"一般纳税人": VAT_GENERAL_UNIFIED, "小规模纳税人": VAT_SMALL_UNIFIED}
ROWS = {
    "0A00": "全部销售额", "0A00A": "线上交易销售额", "0A00B": VAT_SMALL_THRESHOLD_LABEL,
    "0B01": "销项税额", "0B02": "进项税额", "0B03": "上期留抵税额",
    "0B04": "进项税额转出", "0B05": "应抵扣税额合计", "0B06": "实际抵扣税额",
    "0B07": "按一般计税方法计算的应纳税额", "0B08": "期末留抵税额",
    "0B09": "加计抵减额", "0B10": "按简易计税方法计算的应纳税额",
    "0B11": "应纳税额减征额", "0B20": "应纳税额合计",
    "0C01": "本期抵减预缴税额", "0C02": "本期应补退税额",
    "0D01": "城市维护建设税本期应补退税额", "0D02": "教育费附加本期应补退费额",
    "0D03": "地方教育附加本期应补退费额",
}
GENERAL_ACTIVITY = {"0B01", "0B02", "0B03", "0B04", "0B05", "0B06", "0B07", "0B08", "0B09"}
COMMON_UNMODELED = {"0A00A", "0A00B", "0C01", "0D01", "0D02", "0D03"}
GENERAL_UNMODELED = {"0B03", "0B08", "0B09", "0B10", "0B11"}
ZERO = Decimal(0)


def unified_main(title: str, preview: list[tuple]) -> bool:
    if _label(title) == _label(UNIFIED_TITLE):
        return True
    return any(
        any(_label(value) == _label(UNIFIED_TITLE) for value in row)
        or {"栏次", GENERAL_CURRENT} <= {_label(value) for value in row}
        for row in preview
    )


def workbook_metadata(previews: list[tuple[str, list[tuple]]]) -> tuple[set[str], set[str]]:
    periods, qualifications = set(), set()
    for title, rows in previews:
        if _label(title) in {"封面", "业务信息表"}:
            periods.update(_context(rows, set()))
        for row in rows:
            labels = tuple(_label(cell) for cell in row)
            if not any(label.endswith("纳税人资格") or label == "纳税人类型" for label in labels):
                continue
            raw = " ".join(clean(cell) for cell in row)
            qualifications.update(CHECKMARK.findall(raw))
            qualifications.update(TYPE_BY_NAME.keys() & set(labels))
    return periods, qualifications


def unified_appendix(preview: list[tuple]) -> bool:
    return any(any(_label(value) == "7=1+3+5" for value in row) for row in preview)


def _general_sales_details(rows: list[tuple], main: dict[str, Decimal]) -> dict[str, Decimal]:
    if not rows:
        return {}
    for header in rows:
        sales_column = _column(header, {"7=1+3+5"})
        tax_column = _column(header, {"8=2+4+6"})
        if sales_column is not None and tax_column is not None and tax_column == sales_column + 1:
            break
    else:
        return {}
    first_amount = sales_column - 6
    code_column = first_amount - 1
    if (code_column < 2 or [_label(cell) for cell in header[first_amount:sales_column]] != list("123456")
            or [_label(cell) for cell in header[tax_column + 1:tax_column + 3]] != ["9=7+8", "10"]):
        return {}
    deduction_column = tax_column + 2
    result = {}
    outside_scope = False
    for row in rows:
        if len(row) <= deduction_column:
            continue
        code = _row_code(row[code_column]).upper()
        if not re.fullmatch(r"1[A-Z](?:[0-9A-Z]{2}|\.\.)[A-Z]?", code):
            continue
        sales, tax, deduction = (_amount(row[index]) for index in (sales_column, tax_column, deduction_column))
        raw_rate = clean(row[code_column - 1]).strip()
        rate = next((key for key, fraction in UNIFIED_GENERAL_RATES.items()
                     if raw_rate in {f"{key}%", str(fraction)}), None)
        if not code.startswith("1A") or _label(row[code_column - 2]) != "全部业务" or rate is None:
            outside_scope |= bool(sales or tax or deduction or any(_amount(cell) for cell in row[first_amount:]))
            continue
        if sales is None and tax is None and not deduction:
            continue
        if sales is None or tax is None or min(sales, tax) < 0 or deduction:
            outside_scope = True
            continue
        key = f"vat_unified_sales_{rate}"
        if key in result:
            raise ValueError(f"新版销售附表一般计税 {rate}% 业务重复。")
        if abs(money(sales * UNIFIED_GENERAL_RATES[rate]) - tax) > TEMPLATE_AMOUNT_TOLERANCE:
            outside_scope = True
            continue
        result[key] = sales
        result[f"vat_unified_output_{rate}"] = tax
    if outside_scope or not result or main.get("0B01") is None:
        return {}
    rates = unified_sales_rates(result)
    for prefix, code in (("sales", "0A00"), ("output", "0B01")):
        total = sum(result[f"vat_unified_{prefix}_{rate}"] for rate in rates)
        if abs(total - main[code]) > TEMPLATE_AMOUNT_TOLERANCE:
            raise ValueError(f"新版增值税主表 {code} 与销售附表合计不一致。")
    return result


def threshold_evidence(rows: list[tuple], period: str) -> tuple[Decimal | None, bool]:
    """Return usable sales evidence and flag activity outside the all-exempt scope."""
    header = next((row for row in rows if any(_label(value) == "7=1+3+5" for value in row)), None)
    if header is None:
        return None, False
    columns = [index for index, value in enumerate(header) if _label(value).startswith("11=")]
    if len(columns) != 1:
        return None, False
    column = columns[0]
    deduction = _column(header, {"10"})
    total_sales = _column(header, {"7=1+3+5"})
    tax_columns = [index for index, value in enumerate(header)
                   if _label(value) == "8=2+4+6" or _label(value).startswith("12=")]
    evidence: dict[str, Decimal | None] = {}
    adjustments = False
    for row in rows:
        codes = {_label(value).upper() for value in row[:column]} & {"1Z01", "1Z02", "1Z03"}
        if not codes:
            continue
        if len(codes) != 1:
            raise ValueError("新版增值税销售附表未达起征点栏次结构无效。")
        key, = codes
        if key in evidence:
            raise ValueError(f"新版增值税销售附表 {key} 重复。")
        evidence[key] = _amount(row[column])
        checks = [deduction, *tax_columns] if key != "1Z01" else [deduction, total_sales, *tax_columns]
        adjustments |= any(_amount(row[index]) for index in checks if index is not None and index < len(row))
    sales = evidence.get("1Z02")
    total = evidence.get("1Z03")
    if not any(evidence.values()) and not adjustments:
        return (ZERO if sales == total == ZERO else None), False
    row_period(None, _context(rows[:8], {period}))
    if adjustments or sales is None or sales <= 0 or evidence.get("1Z01") or total != sales:
        return None, True
    return sales, False


def _header(rows: list[tuple]) -> tuple[int, int, int | None, int]:
    for index, row in enumerate(rows):
        code = _column(row, {"栏次"})
        current = _column(row, {GENERAL_CURRENT, "一般项目本期金额"})
        refund = _column(row, {REFUND_CURRENT, "即征即退项目本期金额"})
        if code is not None and current is not None and code < current:
            return code, current, refund, index + 1
    raise ValueError("新版增值税主表缺少“栏次”或“一般项目本期数”列。")


def _check_equal(expected: Decimal, actual: Decimal, codes: str) -> None:
    if abs(expected - actual) > TEMPLATE_AMOUNT_TOLERANCE:
        raise ValueError(f"新版增值税主表 {codes} 的本期金额校验不一致。")


def _read_input_appendix(rows: list[tuple], period: str, general: dict[str, Decimal],
                         refund: dict[str, Decimal]) -> dict[str, Decimal]:
    if not rows:
        return {}
    row_period(None, _context(rows[:5], {period}))
    values = {}
    seen = set()
    for row in rows:
        if len(row) < 2 or (code := _row_code(row[1]).upper()) not in INPUT_APPENDIX_CELLS:
            continue
        label, index = INPUT_APPENDIX_CELLS[code]
        if code in seen or _label(row[0]) != label or len(row) <= index:
            raise ValueError(f"新版增值税进项附表 {code} 栏位重复或表式无效。")
        seen.add(code)
        if (value := _amount(row[index])) is not None:
            values[code] = value
    for total, (main, part) in INPUT_APPENDIX_TOTALS.items():
        if part in values and main in refund:
            _check_equal(refund[main], values[part], f"{main} 即征即退列与进项附表 {part}")
        if total in values and main in general:
            refund_amount = values.get(part, refund.get(main, ZERO))
            _check_equal(general[main] + refund_amount, values[total], f"{main} 与进项附表 {total}")
    return values


def read_unified_main(
    rows: list[tuple], inherited: set[str], qualifications: set[str], appendix: list[tuple],
    *, input_appendix: list[tuple] | None = None,
) -> list[dict]:
    code, current, refund, start = _header(rows)
    amount: dict[str, Decimal] = {}
    unseen_codes: dict[str, Decimal] = {}
    refund_amounts: dict[str, Decimal] = {}
    refund_used = False
    seen = set()
    for row in rows[start:]:
        key = _row_code(row[code]).upper()
        if not re.fullmatch(r"0[A-D][0-9]{2}[A-Z]?", key):
            continue
        if key in seen:
            raise ValueError(f"新版增值税主表栏次 {key} 重复。")
        seen.add(key)
        if key in ROWS and not any(ROWS[key] in _label(cell) for cell in row[:code]):
            raise ValueError(f"新版增值税主表栏次 {key} 的名称与正式表式不符。")
        if (value := _amount(row[current])) is not None:
            if key in ROWS:
                amount[key] = value
            elif value:
                unseen_codes[f"vat_unified_{key.lower()}"] = value
        if refund is not None and (value := _amount(row[refund])) is not None:
            refund_amounts[key] = value
            refund_used |= bool(value)
    if not {"0A00", "0B20"} <= amount.keys():
        raise ValueError("新版增值税主表缺少已填报的 0A00 全部销售额或 0B20 应纳税额合计。")
    period = row_period(None, _context(rows[:start], inherited))
    if appendix:
        row_period(None, _context(appendix[:8], {period}))
    if int(period[:4]) < MIN_UNIFIED_YEAR:
        raise ValueError("新版增值税主表所属期早于已发布表式的使用范围。")
    if len(qualifications) > 1:
        raise ValueError("新版增值税业务信息表的纳税人资格冲突。")
    general_activity = any(amount.get(key) for key in GENERAL_ACTIVITY)
    if qualifications:
        layout = TYPE_BY_NAME[next(iter(qualifications))]
        if layout == VAT_SMALL_UNIFIED and general_activity:
            raise ValueError("业务信息表标为小规模纳税人，主表却含一般计税金额。")
    elif general_activity:
        layout = VAT_GENERAL_UNIFIED
    else:
        raise ValueError("无法确认新版增值税的纳税人资格，请保留业务信息表 104 纳税人资格的已选值。")
    input_values = {}
    if layout == VAT_GENERAL_UNIFIED and input_appendix:
        input_values = _read_input_appendix(input_appendix, period, amount, refund_amounts)
        refund_used |= any(input_values.get(key) for key in ("2C01", "2C02"))

    def get(key: str) -> Decimal:
        return amount.get(key, ZERO)

    if general_activity and not {"0B01", "0B06", "0B07"} <= amount.keys():
        raise ValueError("新版主表缺少一般计税的销项税额、实际抵扣税额或应纳税额。")
    if {"0B02", "0B03", "0B05"} <= amount.keys():
        _check_equal(get("0B02") + get("0B03") - get("0B04"), get("0B05"), "0B02 至 0B05")
    if "0B05" in amount and {"0B01", "0B06"} <= amount.keys():
        _check_equal(min(get("0B01"), get("0B05")), get("0B06"), "0B01、0B05、0B06")
    if "0B08" in amount and {"0B05", "0B06"} <= amount.keys():
        _check_equal(get("0B05") - get("0B06"), get("0B08"), "0B05、0B06、0B08")
    _check_equal(get("0B01") - get("0B06"), get("0B07"), "0B01、0B06、0B07")
    _check_equal(get("0B07") - get("0B09") + get("0B10") - get("0B11"), get("0B20"), "0B07 至 0B20")
    if "0C02" in amount:
        _check_equal(get("0B20") - get("0C01"), get("0C02"), "0B20、0C01、0C02")
    if get("0C01") < 0 or (get("0C01") > 0 and get("0C01") > get("0B20")):
        raise ValueError("新版增值税主表 0C01 抵减预缴税额超出可用应纳税额。")

    result = {"vat_due": get("0B20"), **unseen_codes}
    unsupported = set(COMMON_UNMODELED)
    if layout == VAT_GENERAL_UNIFIED:
        result.update({"vat_unified_sales": get("0A00"), "vat_unified_output": get("0B01"),
                       "vat_input_tax": get("0B06")})
        if "2A01" in input_values:
            result[VAT_SPECIAL_INVOICE_INPUT.key] = input_values["2A01"]
        if "0B04" in amount:
            result[VAT_INPUT_TRANSFER.key] = amount["0B04"]
        if not refund_used and not any(get(key) for key in ("0A00B", "0B10")):
            result.update(_general_sales_details(appendix, amount))
        positions = ("0B01", "0B02", "0B03", "0B08")
        if set(positions) <= amount.keys():
            result.update((key, amount[position]) for key, position in zip(VAT_CARRY_KEYS.values(), positions))
        unsupported |= GENERAL_UNMODELED
        if get("0B02") != get("0B06"):
            result["vat_unified_input_adjustment"] = get("0B02") - get("0B06")
    else:
        result.update({"vat_small_total_sales": get("0A00"),
                       "vat_small_unified_gross": get("0B10"), "vat_small_unified_relief": get("0B11")})
        appendix_sales, complex_threshold = threshold_evidence(appendix, period)
        threshold_sales = amount.get("0A00B")
        if threshold_sales is not None and appendix_sales is not None:
            _check_equal(appendix_sales, threshold_sales, "0A00b 与销售附表 1Z02")
        elif threshold_sales is None and appendix_sales:
            threshold_sales = appendix_sales
        if threshold_sales is not None:
            result[VAT_SMALL_THRESHOLD_SALES] = threshold_sales
        if complex_threshold:
            result["vat_small_threshold_unverified"] = Decimal(1)
        unsupported.discard("0A00B")
    if {"0C01", "0C02"} <= amount.keys():
        result[VAT_PREPAYMENT.key] = amount["0C01"]
        result[VAT_PAYABLE] = amount["0C02"]
        unsupported.discard("0C01")
    for key in sorted(unsupported):
        if get(key):
            result[f"vat_unified_{key.lower()}"] = get(key)
    if refund_used:
        result["vat_unified_refund_project"] = Decimal(1)
    return [_record(period, VAT, layout, key, value) for key, value in result.items()]
