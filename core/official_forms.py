"""Adapters for verified sections of published tax forms and tax-source exports."""

from decimal import Decimal
import re

from .periods import clean, parse_date, period_for_dates, period_from_header, row_period
from .schema import (
    FORM_BY_KEY, STAMP, STAMP_MAIN, STAMP_SETTLEMENT_COLUMNS, STAMP_SOURCE, STAMP_TOPICS,
    VAT, VAT_GENERAL_LEGACY, VAT_INPUT_TRANSFER, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SALES_LEGACY, VAT_SMALL_LEGACY,
    parse_amount,
)
from .vat_carry import VAT_CARRY_KEYS

VAT_PREFIX = "增值税及附加税费申报表"
VAT_MAIN_TITLE = "增值税及附加税费申报表（一般纳税人适用）"
VAT_SALES_TITLE = "增值税及附加税费申报表附列资料（一）"
VAT_SMALL_TITLE = "增值税及附加税费申报表（小规模纳税人适用）"
STAMP_TITLE = "印花税税源明细表"
STAMP_MAIN_TITLE = "财产和行为税纳税申报表"
TEMPLATE_AMOUNT_TOLERANCE = Decimal("0.02")
LEGACY_MAX_YEAR = 2026
LEGACY_GOODS_RATE = Decimal("0.13")
LEGACY_SERVICE_RATE = Decimal("0.06")
LEGACY_VAT_PREPAYMENT_ROW = 28
LEGACY_VAT_EXPORT_PREPAYMENT_ROW = 29
LEGACY_VAT_PAYABLE_ROW = 34
ZERO = Decimal(0)

VAT_MAIN_ROWS = {
    2: "应税货物销售额", 5: "按简易办法计税销售额", 7: "免抵退办法出口销售额",
    8: "免税销售额", 11: "销项税额", 12: "进项税额", 13: "上期留抵税额",
    14: "进项税额转出", 15: "免抵退应退税额", 16: "按适用税率计算的纳税检查应补缴税额",
    18: "实际抵扣税额", 19: "应纳税额", 20: "期末留抵税额",
    21: "简易计税办法计算的应纳税额", 22: "按简易计税办法计算的纳税检查应补缴税额",
    23: "应纳税额减征额", 24: "应纳税额合计",
    25: "期初未缴税额多缴为负数", 27: "本期已缴税额",
    LEGACY_VAT_PREPAYMENT_ROW: "分次预缴税额", LEGACY_VAT_EXPORT_PREPAYMENT_ROW: "出口开具专用缴款书预缴税额",
    LEGACY_VAT_PAYABLE_ROW: "本期应补退税额",
    39: "城市维护建设税本期应补退税额", 40: "教育费附加本期应补退费额",
    41: "地方教育附加本期应补退费额",
}
VAT_MAIN_CORE = {11, 12, 18, 19, 24}
VAT_MAIN_UNSUPPORTED = (5, 7, 8, 13, 15, 16, 20, 21, 22, 23, 25, 27, LEGACY_VAT_PREPAYMENT_ROW,
                        LEGACY_VAT_EXPORT_PREPAYMENT_ROW, 39, 40, 41)
VAT_APPENDIX_HEADER_SALES = "9=1+3+5+7"
VAT_APPENDIX_HEADER_OUTPUT = "10=2+4+6+8"
VAT_APPENDIX_ROWS = {
    1: ("13%税率的货物及加工修理修配劳务", "vat_goods"),
    5: ("6%税率", "vat_service"),
}
LEGACY_SALES_UNIFIED_RATES = {"vat_goods": "13", "vat_service": "6"}
STAMP_BASE_HEADERS = {"计税金额", "计税金额或件数", "计税依据"}
STAMP_DUE_HEADERS = {"应纳税额", "本期应纳税额"}
STAMP_REMISSION_HEADERS = {"减免税额", "减免金额"}
STAMP_TOPIC_HEADERS = {"税目", "征收品目"}
SMALL_ROWS = {
    1: "应征增值税不含税销售额3%征收率",
    4: "应征增值税不含税销售额5%征收率", 7: "销售使用过的固定资产不含税销售额",
    9: "免税销售额", 10: "小微企业免税销售额", 11: "未达起征点销售额",
    12: "其他免税销售额", 13: "出口免税销售额", 15: "本期应纳税额",
    16: "本期应纳税额减征额", 17: "本期免税额", 18: "小微企业免税额",
    19: "未达起征点免税额", 20: "应纳税额合计", 21: "本期预缴税额",
    22: "本期应补退税额", 23: "城市维护建设税本期应补退税额",
    24: "教育费附加本期应补退费额", 25: "地方教育附加本期应补退费额",
}
SMALL_CORE = {1, 10, 15, 16, 18, 20}
SMALL_UNSUPPORTED = (4, 7, 11, 12, 13, 19, 21, 23, 24, 25)


def _label(value: object) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return re.sub(r"[\s:（）(),，、*]", "", clean(value))


def layout_for_preview(title: str, rows: list[tuple]) -> str | None:
    description = "".join(_label(value) for row in rows[:8] for value in row)
    title = _label(title)
    if STAMP_TITLE in title or STAMP_TITLE in description:
        return STAMP_SOURCE
    if STAMP_MAIN_TITLE in title or STAMP_MAIN_TITLE in description:
        if "减免税明细申报附表" not in title and "减免税明细申报附表" not in description:
            return STAMP_MAIN
    vat = _label(VAT_PREFIX)
    if vat not in description and vat not in title:
        return None
    if "小规模纳税人适用" in description or "小规模纳税人适用" in title:
        if "附列资料" not in description and "附列资料" not in title:
            return VAT_SMALL_LEGACY
        return None
    if "附列资料一" in description or "附列资料一" in title or "本期销售情况明细" in description:
        return VAT_SALES_LEGACY
    if any(label in description or label in title for label in ("附列资料", "预缴表", "减免税申报", "业务信息表")):
        return None
    return VAT_GENERAL_LEGACY


def _record(period: str, tax: str, layout: str, key: str, amount: Decimal) -> dict:
    return {"期间": period, "税种": tax, "栏位编码": key,
            "栏位名称": FORM_BY_KEY[key].label if key in FORM_BY_KEY else key,
            "申报金额": amount, "_source_layout": layout}


def _amount(value: object) -> Decimal | None:
    if clean(value) in {"", "-", "--", "—", "——", "－"}:
        return None
    return parse_amount(value)


def _column(row: tuple, labels: set[str]) -> int | None:
    matches = [index for index, cell in enumerate(row) if _label(cell) in labels]
    if len(matches) > 1:
        raise ValueError("正式表头的同一栏位出现多次，无法确认取值列。")
    return matches[0] if matches else None


def _context(rows: list[tuple], inherited: set[str]) -> set[str]:
    return inherited.union(*(period_from_header(row) for row in rows))


def _legacy_period(rows: list[tuple], inherited: set[str]) -> str:
    period = row_period(None, _context(rows, inherited))
    if int(period[:4]) > LEGACY_MAX_YEAR:
        raise ValueError("所属期适用 2027 年起的新表，请提交与所属期匹配的已适配表式。")
    return period


def _row_code(value: object) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return re.split(r"[=（(<]", clean(value).replace(" ", ""), maxsplit=1)[0]


def _current_columns(rows: list[tuple]) -> tuple[int, int, int | None, int]:
    for index, row in enumerate(rows[:-1]):
        if (general := _column(row, {"一般项目"})) is None:
            continue
        if (item := _column(row, {"栏次"})) is None:
            continue
        refund = _column(row, {"即征即退项目"})
        amounts = rows[index + 1]
        current_labels = {"本期数", "本月数"}
        regular = _column(amounts[general:refund], current_labels)
        if regular is None:
            continue
        refund_current = _column(amounts[refund:], current_labels) if refund is not None else None
        return item, general + regular, (refund + refund_current if refund_current is not None else None), index + 2
    raise ValueError("无法识别旧版增值税主表的一般项目本期数列，可能是新表或其他地区表式。")


def _vat_main(rows: list[tuple], inherited: set[str]) -> list[dict]:
    item, current, refund, start = _current_columns(rows)
    period = _legacy_period(rows[:start], inherited)
    amounts: dict[int, Decimal] = {}
    seen_rows: set[int] = set()
    refund_used = False
    for row in rows[start:]:
        code = _row_code(row[item])
        if not code.isascii() or not code.isdigit():
            continue
        key = int(code)
        label = VAT_MAIN_ROWS.get(key)
        if label is None:
            continue
        if not any(label in _label(cell) for cell in row[:item]):
            raise ValueError(f"增值税主表第 {key} 栏的名称与已支持表式不符。")
        if key in seen_rows:
            raise ValueError(f"增值税主表第 {key} 栏重复。")
        seen_rows.add(key)
        if (value := _amount(row[current])) is not None:
            amounts[key] = value
        if refund is not None:
            refund_used |= bool(_amount(row[refund]))
    if not VAT_MAIN_CORE <= amounts.keys():
        raise ValueError("增值税主表缺少完整本期值，请使用已填报且包含第 11、12、18、19、24 栏的导出表。")
    if abs(amounts[11] - amounts[18] - amounts[19]) > TEMPLATE_AMOUNT_TOLERANCE:
        raise ValueError("增值税主表第 11、18、19 栏的税额校验不一致。")
    result = {
        "vat_input_tax": amounts[18],
        "vat_due": amounts[24],
    }
    if 14 in amounts:
        result[VAT_INPUT_TRANSFER.key] = amounts[14]
    if {13, 20} <= amounts.keys():
        positions = (11, 12, 13, 20)
        result.update((key, amounts[position]) for key, position in zip(VAT_CARRY_KEYS.values(), positions))
    prepaid, payable = amounts.get(LEGACY_VAT_PREPAYMENT_ROW), amounts.get(LEGACY_VAT_PAYABLE_ROW)
    if prepaid is not None and payable is not None and not amounts.get(LEGACY_VAT_EXPORT_PREPAYMENT_ROW):
        if amounts[24] - prepaid != payable:
            raise ValueError("增值税主表第 24、28、34 栏的应补退税额校验不一致。")
        result[VAT_PREPAYMENT.key], result[VAT_PAYABLE] = prepaid, payable
    for line in VAT_MAIN_UNSUPPORTED:
        if line == LEGACY_VAT_PREPAYMENT_ROW and VAT_PREPAYMENT.key in result:
            continue
        if amounts.get(line):
            result[f"vat_main_row_{line}"] = amounts[line]
    if refund_used:
        result["vat_main_refund_project"] = Decimal(1)
    if amounts[12] != amounts[18]:
        result["vat_main_input_adjustment"] = amounts[12] - amounts[18]
    if amounts[19] != amounts[24]:
        result["vat_main_due_adjustment"] = amounts[24] - amounts[19]
    if payable is not None and VAT_PAYABLE not in result and payable != amounts[24]:
        result["vat_main_payable_adjustment"] = payable - amounts[24]
    return [_record(period, VAT, VAT_GENERAL_LEGACY, key, value) for key, value in result.items()]


def _appendix_columns(rows: list[tuple]) -> tuple[int, int, int, int, int]:
    for index, row in enumerate(rows):
        positions = [_column(row, {VAT_APPENDIX_HEADER_SALES}), _column(row, {VAT_APPENDIX_HEADER_OUTPUT}),
                     _column(row, {"12", ">12"})]
        if None in positions:
            continue
        sales, tax, deduction = positions
        for heading in reversed(rows[:index]):
            item = _column(heading, {"序号", "栏次"})
            if item is not None and item < sales:
                return item, sales, tax, deduction, index + 1
        if sales > 8 and [_label(val) for val in row[sales - 8:sales]] == [str(n) for n in range(1, 9)]:
            return sales - 9, sales, tax, deduction, index + 1
        raise ValueError("增值税销售附表缺少可辨识的项目序号列。")
    raise ValueError("无法识别旧版增值税销售附表的第 9、10、12 列。")


def _vat_sales(rows: list[tuple], inherited: set[str]) -> list[dict]:
    item, sales, tax, deduction, start = _appendix_columns(rows)
    period = _legacy_period(rows[:start], inherited)
    result = {}
    seen_rows = set()
    for row in rows[start:]:
        code = _row_code(row[item]).lower()
        if not re.fullmatch(r"(?:[1-9]|1[0-9])(?:[abc])?", code):
            continue
        if code in seen_rows:
            raise ValueError(f"增值税销售附表第 {code} 行重复。")
        seen_rows.add(code)
        sales_value, tax_value = _amount(row[sales]), _amount(row[tax])
        spec = VAT_APPENDIX_ROWS.get(int(code)) if code.isdigit() else None
        if spec is None:
            if sales_value or tax_value:
                result[f"vat_sales_row_{code}"] = sales_value or tax_value
            continue
        label, prefix = spec
        if not any(_label(label) == _label(cell) for cell in row[:item]):
            raise ValueError(f"增值税销售附表第 {code} 行的项目名称与已支持表式不符。")
        if sales_value is None or tax_value is None:
            raise ValueError(f"增值税销售附表第 {code} 行的金额或税额缺失。")
        result[f"{prefix}_sales"] = sales_value
        result[f"{prefix}_output"] = tax_value
        if (deducted := _amount(row[deduction])):
            result[f"vat_sales_deduction_row_{code}"] = deducted
    if {"1", "5"} - seen_rows:
        raise ValueError("增值税销售附表缺少第 1 行或第 5 行。")
    return [_record(period, VAT, VAT_SALES_LEGACY, key, value) for key, value in result.items()]


def _small_columns(rows: list[tuple]) -> tuple[int, int, int, int]:
    for index, row in enumerate(rows[:-1]):
        item = _column(row, {"栏次"})
        current = _column(row, {"本期数"})
        cumulative = _column(row, {"本年累计"})
        if item is None or current is None or cumulative is None or not item < current < cumulative:
            continue
        detail = rows[index + 1][current:cumulative]
        goods = _column(detail, {"货物及劳务", "货物及加工修理修配劳务", "货物及加工修理修配服务"})
        services = _column(detail, {"服务不动产和无形资产"})
        if goods is not None and services is not None:
            return item, current + goods, current + services, index + 2
    raise ValueError("无法识别旧版小规模增值税主表的货物、服务本期数列。")


def _vat_small(rows: list[tuple], inherited: set[str]) -> list[dict]:
    item, goods, services, start = _small_columns(rows)
    period = _legacy_period(rows[:start], inherited)
    found: dict[int, tuple[Decimal | None, Decimal | None]] = {}
    for row in rows[start:]:
        code = re.match(r"^[0-9]+", _row_code(row[item]))
        if code is None or (number := int(code[0])) not in SMALL_ROWS:
            continue
        label = SMALL_ROWS[number]
        if not any(label in _label(value) for value in row[:item]):
            raise ValueError(f"小规模增值税主表第 {number} 栏名称与已支持表式不符。")
        if number in found:
            raise ValueError(f"小规模增值税主表第 {number} 栏重复。")
        found[number] = _amount(row[goods]), _amount(row[services])
    if not SMALL_CORE <= found.keys() or all(amount is None for amount in found[20]):
        raise ValueError("小规模增值税主表缺少第 1、10、15、16、18 或 20 栏，请使用已填报导出表。")
    for category in range(2):
        gross, relief, due, prepaid, payable = (
            found.get(number, (None, None))[category] for number in (15, 16, 20, 21, 22)
        )
        if (gross or ZERO) - (relief or ZERO) != (due or ZERO):
            raise ValueError("小规模增值税主表本期第 15、16、20 栏不一致。")
        if payable is not None and (due or ZERO) - (prepaid or ZERO) != payable:
            raise ValueError("小规模增值税主表本期第 20、21、22 栏不一致。")
        for total, components in ((9, (10, 11, 12)), (17, (18, 19))):
            declared = found.get(total, (None, None))[category]
            expected = sum(found.get(number, (None, None))[category] or ZERO for number in components)
            if declared is not None and declared != expected:
                raise ValueError(f"小规模增值税主表本期第 {total} 栏与其明细不一致。")
    sales = tuple((taxed or ZERO) + (exempt or ZERO) for taxed, exempt in zip(found[1], found[10]))
    result = {
        "vat_small_goods_sales": sales[0],
        "vat_small_service_sales": sales[1],
        "vat_due": sum(value or ZERO for value in found[20]),
    }
    for key, position in (("taxable_sales", 1), ("exempt_sales", 10), ("gross", 15), ("relief", 16),
                          ("exempt_tax", 18), ("due", 20)):
        for category, value in zip(("goods", "services"), found[position]):
            result[f"vat_small_historical_{key}_{category}"] = value or ZERO
    for number in SMALL_UNSUPPORTED:
        if any(found.get(number, ())):
            result[f"vat_small_row_{number}"] = sum(value or ZERO for value in found[number])
    return [_record(period, VAT, VAT_SMALL_LEGACY, key, value) for key, value in result.items()]


def _stamp_rows(rows: list[tuple], inherited: set[str], layout: str) -> list[dict]:
    is_main = layout == STAMP_MAIN
    for index, row in enumerate(rows):
        topic = _column(row, STAMP_TOPIC_HEADERS)
        base = _column(row, STAMP_BASE_HEADERS)
        tax_column = _column(row, {"税种"})
        if topic is not None and base is not None and (not is_main or tax_column is not None):
            break
    else:
        raise ValueError("印花税正式表缺少税目、计税金额或税种列。")
    context = _context(rows[:index], inherited)
    due = _column(row, STAMP_DUE_HEADERS)
    remission = _column(row, STAMP_REMISSION_HEADERS)
    paid = _column(row, {"已缴税额"}) if is_main else None
    payable = _column(row, {"应补退税额", "本期应补退税额"}) if is_main else None
    start = _column(row, {"税款所属期起", "所属期起"})
    end = _column(row, {"税款所属期止", "所属期止"})
    if (start is None) != (end is None):
        raise ValueError("印花税税源明细表的所属期起止列须同时存在。")
    periods = set()
    result: dict[str, Decimal] = {}
    topics = {item.label: item for item in STAMP_TOPICS}
    missing_due = set()
    settlement_columns = dict(zip(STAMP_SETTLEMENT_COLUMNS, (remission, paid, payable)))
    missing_settlement = set()
    for row in rows[index + 1:]:
        if is_main and _label(row[tax_column]) != STAMP:
            continue
        label = _label(row[topic])
        if not label or label in {"合计", "小计", "总计", "本页合计", "本页小计", "按次申报", "按期申报"}:
            continue
        base_value = _amount(row[base])
        due_value = _amount(row[due]) if due is not None else None
        adjustments = {key: _amount(row[column]) for key, column in settlement_columns.items() if column is not None}
        if base_value is None and due_value is None and not any(value is not None for value in adjustments.values()):
            continue
        row_context = set(context)
        if start is not None and end is not None and (clean(row[start]) or clean(row[end])):
            row_context.add(period_for_dates(parse_date(row[start]), parse_date(row[end])))
        periods.add(row_period(None, row_context))
        if contract := topics.get(label):
            if base_value is None:
                raise ValueError(f"{label}税源记录缺少计税金额。")
            result[contract.base] = result.get(contract.base, ZERO) + base_value
            if due_value is None:
                missing_due.add(contract)
            else:
                result[contract.due] = result.get(contract.due, ZERO) + due_value
            if is_main:
                relief, payment, balance = (adjustments.get(key) for key in STAMP_SETTLEMENT_COLUMNS)
                if None not in (due_value, relief, payment, balance) and due_value - relief - payment != balance:
                    raise ValueError(f"{label}应补（退）税额与应纳税额、减免税额和已缴税额不一致。")
                for suffix, value in adjustments.items():
                    key = contract.settlement_field(suffix)
                    if value is None:
                        missing_settlement.add(key)
                    else:
                        result[key] = result.get(key, ZERO) + value
            elif adjustments.get("remission"):
                result[f"{layout}_remission"] = Decimal(1)
        elif base_value or due_value or any(adjustments.values()):
            result[f"{layout}_other_items"] = Decimal(1)
    if is_main and not periods:
        return []
    if len(periods) != 1 or not any(contract.base in result for contract in topics.values()):
        raise ValueError("印花税正式表需包含同期买卖合同或租赁合同计税记录。")
    for contract in STAMP_TOPICS:
        if contract not in missing_due:
            continue
        if is_main:
            raise ValueError(f"财产和行为税纳税申报表中，{contract.label}应纳税额缺失。")
        result.pop(contract.due, None)
    if any(key in result for key in missing_settlement):
        result["stamp_main_settlement_partial"] = Decimal(1)
    for key in missing_settlement:
        result.pop(key, None)
    period = next(iter(periods))
    return [_record(period, STAMP, layout, key, value) for key, value in result.items()]


def read_official(layout: str, rows: list[tuple], inherited: set[str]) -> list[dict]:
    if layout in {STAMP_SOURCE, STAMP_MAIN}:
        return _stamp_rows(rows, inherited, layout)
    readers = {VAT_GENERAL_LEGACY: _vat_main, VAT_SALES_LEGACY: _vat_sales, VAT_SMALL_LEGACY: _vat_small}
    return readers[layout](rows, inherited)
