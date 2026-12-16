"""Build a reviewable Excel draft with separate sheets for each supported tax."""

from copy import copy
from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .official_forms import (
    LEGACY_GOODS_RATE, LEGACY_MAX_YEAR, LEGACY_SERVICE_RATE, LEGACY_VAT_PAYABLE_ROW, LEGACY_VAT_PREPAYMENT_ROW,
    SMALL_ROWS, STAMP_MAIN_TITLE, STAMP_TITLE, VAT_MAIN_TITLE,
    VAT_APPENDIX_HEADER_OUTPUT, VAT_APPENDIX_HEADER_SALES, VAT_APPENDIX_ROWS, VAT_MAIN_ROWS, VAT_SALES_TITLE,
    VAT_SMALL_TITLE, _row_code,
)
from .periods import period_dates
from .schema import (
    DRAFT_NOTICE, DUE_FIELDS, PROFIT_SOURCE, SMALL_LAYOUTS, STAMP, STAMP_AUDIT, STAMP_GOODS, STAMP_MAIN,
    STAMP_SETTLEMENT_COLUMNS,
    STAMP_SOURCE, STAMP_TOPICS, VAT,
    UNIFIED_GENERAL_RATES,
    VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED, VAT_INPUT_TRANSFER, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SALES_LEGACY,
    VAT_SPECIAL_INVOICE_INPUT,
    VAT_SMALL_THRESHOLD_SALES, VAT_SMALL_UNIFIED, VAT_UNIFIED_SALES, legacy_sales_match,
    money, unified_sales_match, unified_sales_rates,
)
from .risk_review import NOTICE
from .tax_executor import ACCOUNT_SCOPE_ALERTS, Draft, Line
from .taxpayer import TaxpayerIdentity
from .unified_vat import (
    GENERAL_CURRENT, INPUT_APPENDIX_SHEET, INPUT_APPENDIX_TITLE, REFUND_CURRENT, ROWS as UNIFIED_ROWS, UNIFIED_TITLE,
)
from .vat_carry import VAT_CARRY_KEYS

AMOUNT_FORMAT = "#,##0.00"
PREFILL_FILL = PatternFill("solid", fgColor="E4F1FB")
REVIEW_FILL = PatternFill("solid", fgColor="FFF2D6")
OFFICIAL_VAT_MAIN = "新版增值税主表（官方表样）"
OFFICIAL_VAT_SALES = "新版增值税销售附表（官方表样）"
OFFICIAL_VAT_INPUTS = "新版增值税进项附表（官方表样）"
OFFICIAL_VAT_TEMPLATE = Path(__file__).with_name("templates") / "vat_main_2027.xlsx"
OFFICIAL_GENERAL_SALES_FIRST_ROW = 8
AMOUNT_COLUMN_PADDING = 3
LEGACY_MAIN_LABELS = VAT_MAIN_ROWS | {
    1: "按适用税率计税销售额", 3: "应税劳务销售额", 4: "纳税检查调整的销售额",
    6: "简易计税纳税检查调整的销售额", 9: "免税货物销售额", 10: "免税劳务销售额",
    17: "应抵扣税额合计", 26: "实收出口开具专用缴款书退税额", 30: "本期缴纳上期应纳税额",
    31: "本期缴纳欠缴税额", 32: "期末未缴税额（多缴为负数）", 33: "欠缴税额（≥0）",
    35: "即征即退实际退税额", 36: "期初未缴查补税额", 37: "本期入库查补税额", 38: "期末未缴查补税额",
}
LEGACY_SALES_LABELS = {
    "1": VAT_APPENDIX_ROWS[1][0], "2": "13%税率的服务、不动产和无形资产",
    "3": "9%税率的货物及加工修理修配劳务", "4": "9%税率的服务、不动产和无形资产",
    "5": VAT_APPENDIX_ROWS[5][0], "6": "即征即退货物及加工修理修配劳务",
    "7": "即征即退服务、不动产和无形资产", "8": "6%征收率",
    "9a": "5%征收率的货物及加工修理修配劳务", "9b": "5%征收率的服务、不动产和无形资产",
    "10": "4%征收率", "11": "3%征收率的货物及加工修理修配劳务", "12": "3%征收率的服务、不动产和无形资产",
    "13a": "预征率", "13b": "预征率", "13c": "预征率",
    "14": "简易计税即征即退货物及加工修理修配劳务", "15": "简易计税即征即退服务、不动产和无形资产",
    "16": "免抵退税货物及加工修理修配劳务", "17": "免抵退税服务、不动产和无形资产",
    "18": "免税货物及加工修理修配劳务", "19": "免税服务、不动产和无形资产",
}
LEGACY_SMALL_LABELS = SMALL_ROWS | {
    2: "增值税专用发票不含税销售额", 3: "其他增值税发票不含税销售额",
    5: "增值税专用发票不含税销售额", 6: "其他增值税发票不含税销售额",
    8: "其他增值税发票不含税销售额", 14: "其他增值税发票不含税销售额",
}


def _style_header(sheet) -> None:
    sheet.freeze_panes = "B2"
    for cell in sheet[1]:
        cell.font = Font(bold=True)


def _sum_if_complete(*amounts):
    return sum(amounts) if all(amount is not None for amount in amounts) else None


def _official_review(workbook, draft: Draft, source_layouts: list[str]) -> None:
    lines = {line.field: line for line in draft.lines}
    amounts = {field: line.amount for field, line in lines.items()}
    unresolved_scope = {alert.code for alert in draft.alerts}
    needs_scope_review = bool(unresolved_scope & (ACCOUNT_SCOPE_ALERTS | {
        "UNMAPPED_RETURN_FIELD", "UNIFIED_SALES_MISMATCH",
        "VAT_OUTPUT_LEDGER_DIFF", "VAT_OUTPUT_UNVERIFIED",
    }))
    if {STAMP_SOURCE, STAMP_MAIN} & set(source_layouts):
        _stamp_review(workbook, draft.period, lines,
                      bool(unresolved_scope & (ACCOUNT_SCOPE_ALERTS | {"STAMP_LEDGER_DIFF"})),
                      purchase_unmapped="STAMP_PURCHASE_UNMAPPED" in unresolved_scope)
    if VAT not in draft.tax_burden:
        return
    unified = int(draft.period[:4]) > LEGACY_MAX_YEAR or bool(
        {VAT_GENERAL_UNIFIED, VAT_SMALL_UNIFIED} & set(source_layouts)
    )
    if SMALL_LAYOUTS & set(source_layouts):
        if unified:
            _unified_small_reference(workbook, draft, amounts)
        else:
            _small_reference(workbook, draft, amounts)
        return
    rates = unified_sales_rates(amounts) if unified else frozenset()
    if rates:
        eligible = not needs_scope_review and unified_sales_match(amounts) is True and all(
            min(amounts[f"vat_unified_sales_{rate}"], amounts[f"vat_unified_output_{rate}"]) >= 0
            and lines[f"vat_unified_output_{rate}"].tax_rate == UNIFIED_GENERAL_RATES[rate]
            for rate in rates
        )
        _unified_sales_draft(workbook, draft.period, rates, amounts if eligible else {})
    carry = VAT_CARRY_KEYS["output"] in amounts
    if not unified and VAT_SALES_LEGACY in source_layouts:
        _legacy_sales_review(workbook, draft.period, lines,
                             needs_scope_review or (carry and legacy_sales_match(amounts) is not True))
    if carry:
        _carry_reference(workbook, draft, amounts, unified)
        return
    active_unified = VAT_GENERAL_UNIFIED in source_layouts
    output = (amounts["vat_unified_output"] if active_unified else
              _sum_if_complete(amounts["vat_goods_output"], amounts["vat_service_output"]))
    vat_amounts = (output, amounts["vat_input_tax"], amounts["vat_due"])
    if needs_scope_review or any(amount is None or amount < 0 for amount in vat_amounts):
        vat_amounts = (None, None, None)
    output, deductible, main_due = vat_amounts
    if unified:
        if active_unified or VAT_GENERAL_LEGACY in source_layouts:
            rows = [
                ("0B01", output), ("0B02", None), ("0B03", None), ("0B06", deductible),
                ("0B07", main_due), ("0B20", None), ("0C01", None), ("0C02", None),
            ]
            if VAT_UNIFIED_SALES.key in amounts:
                rows.insert(0, ("0A00", amounts["vat_unified_sales"] if not needs_scope_review else None))
            _unified_reference(workbook, draft.period, "新版增值税主表填报对照", rows)
        return
    if VAT_GENERAL_LEGACY in source_layouts:
        legacy_values = {11: output, 12: None, 18: deductible, 19: main_due, 24: main_due}
        _official_sheet(workbook, "增值税主表填报对照", draft.period, [
            *((VAT_MAIN_TITLE, f"一般项目本期第 {code} 栏 · {VAT_MAIN_ROWS[code]}", amount)
              for code, amount in legacy_values.items()),
            (VAT_MAIN_TITLE, "累计数、进项抵扣明细、实际应补退及附加税费", None),
        ])
        _legacy_main_draft(workbook, draft.period, legacy_values)


def _legacy_sales_review(workbook, period: str, lines: dict[str, Line], suspended: bool) -> None:
    values = {}
    reference = []
    for (code, (label, prefix)), expected_rate in zip(VAT_APPENDIX_ROWS.items(), (LEGACY_GOODS_RATE, LEGACY_SERVICE_RATE)):
        output = lines.get(f"{prefix}_output")
        enabled = not suspended and output is not None and output.tax_rate == expected_rate
        amounts = (lines[f"{prefix}_sales"].amount, output.amount) if enabled else (None, None)
        if any(amount is not None and amount < 0 for amount in amounts):
            amounts = (None, None)
        values[str(code)] = amounts
        for column, field, amount in zip((9, 10), ("销售额", "销项税额"), amounts):
            reference.append((VAT_SALES_TITLE, f"第 {code} 行第 {column} 列 · {label} {field}", amount))
    reference.append((VAT_SALES_TITLE, "各类发票拆分、扣除项目和其余税率", None))
    _official_sheet(workbook, "增值税销售附表填报对照", period, reference)
    _legacy_sales_draft(workbook, period, values)


def _carry_reference(workbook, draft: Draft, amounts: dict, unified: bool) -> None:
    fields = (
        (11, "0B01", "销项税额", VAT_CARRY_KEYS["output"]),
        (12, "0B02", "本期进项税额", VAT_CARRY_KEYS["input"]),
        (13, "0B03", "上期留抵税额", VAT_CARRY_KEYS["opening"]),
        (18, "0B06", "实际抵扣税额", "vat_input_tax"),
        (19, "0B07", "按一般计税方法计算的应纳税额", "vat_due"),
        (20, "0B08", "期末留抵税额", VAT_CARRY_KEYS["closing"]),
    )
    alerts = {alert.code for alert in draft.alerts}
    suspended = bool(alerts & (ACCOUNT_SCOPE_ALERTS | {"UNIFIED_SALES_MISMATCH"}))
    eligible = {} if suspended else amounts
    if alerts & {"VAT_OPENING_LEDGER_DIFF", "VAT_OPENING_LEDGER_ONLY"}:
        affected = {VAT_CARRY_KEYS["opening"], VAT_CARRY_KEYS["closing"], "vat_input_tax", "vat_due",
                    VAT_PREPAYMENT.key, VAT_PAYABLE, VAT_INPUT_TRANSFER.key}
        eligible = {key: value for key, value in eligible.items() if key not in affected}
    if VAT_INPUT_TRANSFER.key in amounts:
        fields = (*fields, (14, "0B04", VAT_INPUT_TRANSFER.label, VAT_INPUT_TRANSFER.key))
    if unified:
        rows = [(new, eligible.get(key)) for _, new, _, key in fields]
        if VAT_UNIFIED_SALES.key in amounts:
            rows.insert(0, ("0A00", eligible.get(VAT_UNIFIED_SALES.key)))
        due = eligible.get("vat_due")
        available = _sum_if_complete(eligible.get(VAT_CARRY_KEYS["input"]), eligible.get(VAT_CARRY_KEYS["opening"]))
        transfer = eligible.get(VAT_INPUT_TRANSFER.key, Decimal(0))
        deductible = available - transfer if due is not None and available is not None and transfer is not None else None
        rows.extend((
            ("0B05", deductible), ("0B20", due),
            ("0C01", eligible.get(VAT_PREPAYMENT.key)),
            ("0C02", eligible.get(VAT_PAYABLE)),
        ))
        _unified_reference(workbook, draft.period, "新版增值税主表填报对照", rows, include_surcharges=True)
        if OFFICIAL_VAT_INPUTS in workbook:
            _unified_input_draft(workbook[OFFICIAL_VAT_INPUTS], draft.period, eligible if due is not None else {})
        return
    if legacy_sales_match(amounts) is False:
        eligible = {}
    if VAT_PREPAYMENT.key in amounts:
        fields = (*fields, (24, "0B20", VAT_MAIN_ROWS[24], "vat_due"),
                  (LEGACY_VAT_PREPAYMENT_ROW, "0C01", VAT_MAIN_ROWS[LEGACY_VAT_PREPAYMENT_ROW], VAT_PREPAYMENT.key),
                  (LEGACY_VAT_PAYABLE_ROW, "0C02", VAT_MAIN_ROWS[LEGACY_VAT_PAYABLE_ROW], VAT_PAYABLE))
    legacy_rows = [(VAT_MAIN_TITLE, f"{old} · {label}", eligible.get(key)) for old, _, label, key in fields]
    manual = "附加税费" if VAT_PREPAYMENT.key in amounts else "预缴、应补退及附加税费"
    legacy_rows.append((VAT_MAIN_TITLE, manual, None))
    _official_sheet(workbook, "增值税主表填报对照", draft.period, legacy_rows)
    _legacy_main_draft(workbook, draft.period, {old: eligible.get(key) for old, _, _, key in fields})


def _unified_small_reference(workbook, draft: Draft, amounts: dict) -> None:
    sales = amounts.get("vat_small_total_sales")
    if "vat_small_total_sales" not in amounts:
        sales = _sum_if_complete(amounts["vat_small_goods_sales"], amounts["vat_small_service_sales"])
    approved_sales = sales if draft.small_vat_detail else None
    rows = [("0A00", approved_sales)]
    if VAT_SMALL_THRESHOLD_SALES in amounts:
        rows.append(("0A00B", amounts[VAT_SMALL_THRESHOLD_SALES]))
    rows.extend([
        ("0B10", amounts["vat_small_gross"]), ("0B11", amounts["vat_small_relief"]),
        ("0B20", amounts["vat_due"]), ("0C01", amounts.get(VAT_PREPAYMENT.key)), ("0C02", amounts.get(VAT_PAYABLE)),
    ])
    _unified_reference(workbook, draft.period, "新版小规模增值税主表对照", rows)
    if OFFICIAL_VAT_SALES in workbook:
        _small_threshold_appendix(workbook[OFFICIAL_VAT_SALES], draft.period,
                                  amounts.get(VAT_SMALL_THRESHOLD_SALES))


def _unified_reference(
    workbook, period: str, title: str, rows: list[tuple[str, Decimal | None]], *, include_surcharges: bool = False,
) -> None:
    reference = [(UNIFIED_TITLE, f"{code} · {UNIFIED_ROWS[code]}", amount) for code, amount in rows]
    if include_surcharges:
        reference.append((UNIFIED_TITLE, "附加税费", None))
    _official_sheet(workbook, title, period, reference)
    _unified_main_draft(workbook, period, dict(rows))


def _write_official_amount(sheet, address: str, amount: Decimal | None) -> None:
    cell = sheet[address]
    cell.value = amount
    cell.number_format = AMOUNT_FORMAT
    cell.fill = PREFILL_FILL if amount is not None else REVIEW_FILL
    if amount is not None:
        dimension = sheet.column_dimensions[cell.column_letter]
        dimension.width = max(dimension.width, len(f"{amount:,.2f}") + AMOUNT_COLUMN_PADDING)


def _unified_input_draft(sheet, period: str, amounts: dict[str, Decimal | None]) -> None:
    _mark_official_draft(sheet, INPUT_APPENDIX_TITLE)
    start, end = period_dates(period)
    sheet["A3"] = f"税款所属期间：{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"
    for key, address in ((VAT_CARRY_KEYS["input"], "D7"), (VAT_SPECIAL_INVOICE_INPUT.key, "D8"),
                         (VAT_INPUT_TRANSFER.key, "C25")):
        amount = amounts.get(key)
        _write_official_amount(sheet, address, amount if amount is not None and amount >= 0 else None)


def _small_threshold_appendix(sheet, period: str, sales: Decimal | None) -> None:
    _mark_official_sales(sheet, period, active_rows=1)
    total = next(cell.row for cell in sheet["E"] if _row_code(cell.value).upper() == "1Z03")
    _write_official_amount(sheet, f"P{total}", sales)


def _mark_official_sales(sheet, period: str, *, active_rows: int) -> None:
    _mark_official_draft(sheet, VAT_SALES_TITLE)
    start, end = period_dates(period)
    sheet["A3"] = f"税款所属期间：{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"
    for index in range(OFFICIAL_GENERAL_SALES_FIRST_ROW + active_rows,
                       OFFICIAL_GENERAL_SALES_FIRST_ROW + len(UNIFIED_GENERAL_RATES)):
        sheet.row_dimensions[index].hidden = True
    sheet.print_area = f"A1:Q{sheet.max_row}"


def _unified_sales_draft(workbook, period: str, rates: frozenset[str], amounts: dict[str, Decimal | None]) -> None:
    sheet = workbook.create_sheet("新版增值税销售附表预填")
    start, end = period_dates(period)
    sheet.append([DRAFT_NOTICE])
    sheet.append([VAT_SALES_TITLE])
    sheet.append(["税款所属时间", f"{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"])
    sheet.append(["一般计税项目", "税率", "第7列 合计销售额", "第8列 合计销项税额"])
    chosen = [
        (fraction, amounts.get(f"vat_unified_sales_{rate}"), amounts.get(f"vat_unified_output_{rate}"))
        for rate, fraction in UNIFIED_GENERAL_RATES.items() if rate in rates
    ]
    for fraction, sales, output in chosen:
        sheet.append(["一般项目 · 全部业务", fraction, sales, output])
        sheet.cell(sheet.max_row, 2).number_format = "0%"
        for cell in sheet[sheet.max_row][2:]:
            cell.number_format = AMOUNT_FORMAT
            cell.fill = PREFILL_FILL if cell.value is not None else REVIEW_FILL
    sheet.append(["请按税率选择正式附表的对应行，并按凭证复核发票分类、扣除和其他业务。"])
    for row in (1, 2, sheet.max_row):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    for row in (1, 2, 4):
        for cell in sheet[row]:
            cell.font = Font(bold=True)
    for column, width in zip("ABCD", (29, 27, 23, 23)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "C5"
    if OFFICIAL_VAT_SALES in workbook:
        official = workbook[OFFICIAL_VAT_SALES]
        _mark_official_sales(official, period, active_rows=len(chosen))
        for index, (fraction, sales, output) in enumerate(chosen, OFFICIAL_GENERAL_SALES_FIRST_ROW):
            official[f"D{index}"] = fraction
            official[f"D{index}"].number_format = "0%"
            for column, amount in zip("LMN", (sales, output, _sum_if_complete(sales, output))):
                _write_official_amount(official, f"{column}{index}", amount)


def _legacy_sales_draft(workbook, period: str, values: dict[str, tuple[Decimal | None, Decimal | None]]) -> None:
    sheet = workbook.create_sheet("旧版增值税销售附表预填")
    start, end = period_dates(period)
    sheet.append([DRAFT_NOTICE])
    sheet.append([VAT_SALES_TITLE])
    sheet.append(["税款所属时间", f"{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"])
    sheet.append(["纳税人名称", None, None, None, "金额单位：元"])
    sheet.append(["项目", "行次", "增值税专用发票", None, "其他发票", None, "未开具发票", None,
                  "纳税检查调整", None, "合计", None, None, "扣除项目", "扣除后"])
    pair = ["销售额", "销项（应纳）税额"]
    sheet.append([None, None, *pair * 5, "价税合计", "本期实际扣除金额", "含税销售额", "销项（应纳）税额"])
    sheet.append([None, None, *range(1, 9), VAT_APPENDIX_HEADER_SALES, VAT_APPENDIX_HEADER_OUTPUT,
                  "11=9+10", 12, "13=11-12", 14])
    for code, label in LEGACY_SALES_LABELS.items():
        sales, tax = values.get(code, (None, None))
        sheet.append([label, code, *[None] * 8, sales, tax, *[None] * 4])
        for cell in sheet[sheet.max_row][2:]:
            cell.number_format = AMOUNT_FORMAT
            cell.fill = PREFILL_FILL if cell.value is not None else REVIEW_FILL
    sheet.append(["浅蓝为第 1、5 行合计候选金额。请按凭证核对发票分类、扣除项目和其他栏位。"])
    for row in (1, 2, sheet.max_row):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=16)
    for span in ("B3:D3", "A5:A7", "B5:B7", "C5:D5", "E5:F5", "G5:H5", "I5:J5", "K5:M5", "O5:P5"):
        sheet.merge_cells(span)
    for row in (1, 2, 5, 6, 7):
        for cell in sheet[row]:
            cell.font = Font(bold=True)
    sheet.column_dimensions["A"].width = 36
    sheet.column_dimensions["B"].width = 8
    for letter in "CDEFGHIJKLMNOP":
        sheet.column_dimensions[letter].width = 16
    sheet["A2"].alignment = Alignment(horizontal="center")
    sheet.freeze_panes = "C8"
    sheet.print_title_rows = "1:7"
    sheet.print_area = f"A1:P{sheet.max_row}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1


def _legacy_main_draft(workbook, period: str, values: dict[int, Decimal | None]) -> None:
    sheet = workbook.create_sheet("旧版一般纳税人主表预填")
    start, end = period_dates(period)
    sheet.append([DRAFT_NOTICE])
    sheet.append([VAT_MAIN_TITLE])
    sheet.append(["税款所属时间", f"{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"])
    sheet.append(["纳税人名称", None, None, "纳税人识别号", None, "金额单位：元"])
    sheet.append(["项目", "栏次", "一般项目", None, "即征即退项目"])
    sheet.append([None, None, "本期数", "本年累计", "本期数", "本年累计"])
    for code, label in sorted(LEGACY_MAIN_LABELS.items()):
        amount = values.get(code)
        sheet.append([label, code, amount, None, None, None])
        for cell in sheet[sheet.max_row][2:]:
            cell.number_format = AMOUNT_FORMAT
            cell.fill = PREFILL_FILL if cell.value is not None else REVIEW_FILL
    sheet.append(["浅蓝为本期候选金额。请结合原表和附表核对浅黄栏位、纳税人信息及缴款。"])
    for row in (1, 2, sheet.max_row):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    for span in ("B3:F3", "A5:A6", "B5:B6", "C5:D5", "E5:F5"):
        sheet.merge_cells(span)
    for row in (1, 2, 5, 6):
        for cell in sheet[row]:
            cell.font = Font(bold=True)
    sheet["A2"].alignment = Alignment(horizontal="center")
    for column, width in zip("ABCDEF", (48, 9, 19, 19, 19, 19)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "C7"
    sheet.print_title_rows = "1:6"
    sheet.print_area = f"A1:F{sheet.max_row}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1


@dataclass(frozen=True)
class _StampDraftRow:
    label: str
    base: Decimal | None
    rate: Decimal | None
    due: Decimal | None
    settlement: tuple[Decimal | None, ...]


def _stamp_review(workbook, period: str, lines: dict[str, Line], suspended: bool, *, purchase_unmapped: bool) -> None:
    rows = []
    comparison = []
    audit = lines.get(STAMP_AUDIT.key)
    audit_source_missing = audit is not None and any(source.amount is None for source in audit.sources)
    for topic in STAMP_TOPICS:
        if topic.base not in lines:
            continue
        base = lines[topic.base].amount
        due = lines[topic.due].amount
        rate = lines[topic.due].tax_rate
        if (suspended or (topic == STAMP_GOODS and (audit_source_missing or purchase_unmapped))
                or rate != topic.rate or base is None or due is None
                or base < 0 or due != money(base * topic.rate)):
            base = rate = due = None
        comparison.extend(((STAMP_TITLE, f"{topic.label} · 计税金额", base),
                           (STAMP_MAIN_TITLE, f"{topic.label} · 应纳税额", due)))
        settlement = []
        for suffix, label in STAMP_SETTLEMENT_COLUMNS.items():
            line = lines.get(topic.settlement_field(suffix))
            amount = line.amount if due is not None and line is not None else None
            settlement.append(amount)
            if line is not None:
                comparison.append((STAMP_MAIN_TITLE, f"{topic.label} · {label}", amount))
        rows.append(_StampDraftRow(topic.label, base, rate, due, tuple(settlement)))
    comparison.append((STAMP_TITLE, "凭证编号、书立日期、减免信息", None))
    _official_sheet(workbook, "印花税税源填报对照", period, comparison)
    _stamp_main_draft(workbook, period, rows)
    _stamp_source_draft(workbook, period, rows)


def _stamp_source_draft(
    workbook, period: str, rows: list[_StampDraftRow],
) -> None:
    sheet = workbook.create_sheet("印花税税源预填")
    start, end = period_dates(period)
    sheet.append([DRAFT_NOTICE])
    sheet.append([STAMP_TITLE])
    sheet.append(["纳税人名称", None, None, None, "纳税人识别号", None, None, "金额单位：元"])
    sheet.append(["序号", "应税凭证税务编号", "应税凭证编号", "应税凭证名称", "申报期限类型", "应税凭证数量",
                  "税目", "子目", "税款所属期起", "税款所属期止", "应税凭证书立日期", "计税金额",
                  "实际结算日期", "实际结算金额", "税率", "减免性质代码和项目名称", "对方书立人名称",
                  "对方书立人纳税人识别号", "对方书立人涉及金额"])
    for index, row in enumerate(rows, 1):
        sheet.append([index, None, None, None, None, None, row.label, None, start, end, None, row.base,
                      None, None, row.rate, None, None, None, None])
    sheet.append(["浅蓝为规则给出的候选金额和税率。请按合同确认凭证信息、申报期限类型以及是否符合汇总填报条件。"])
    footer = sheet.max_row
    for row in (1, 2, footer):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=19)
    for cell in (*sheet[1], *sheet[2], *sheet[4]):
        cell.font = Font(bold=True)
    for row in range(5, footer):
        for column in (9, 10, 11, 13):
            sheet.cell(row, column).number_format = "yyyy-mm-dd"
        for column in (12, 14, 19):
            sheet.cell(row, column).number_format = AMOUNT_FORMAT
        sheet.cell(row, 15).number_format = "0.00%"
        for column in (4, 5, 6, 11, 12, 15):
            cell = sheet.cell(row, column)
            cell.fill = REVIEW_FILL if cell.value is None else PREFILL_FILL
    for letter, width in zip("ABCDEFGHIJKLMNOPQRS", (8, 19, 16, 19, 17, 16, 12, 9, 15, 15, 19, 16, 16, 16, 11, 26, 17, 25, 19)):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "B5"
    sheet.print_area = f"A1:S{footer}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1


def _stamp_main_draft(
    workbook, period: str, rows: list[_StampDraftRow],
) -> None:
    sheet = workbook.create_sheet("印花税主表预填")
    start, end = period_dates(period)
    sheet.append([DRAFT_NOTICE])
    sheet.append([f"{STAMP_MAIN_TITLE}（印花税）"])
    sheet.append(["序号", "税种", "税目", "税款所属期起", "税款所属期止", "计税依据", "税率",
                  "应纳税额", "减免税额", "已缴税额", "应补（退）税额"])
    for index, row in enumerate(rows, 1):
        sheet.append([index, STAMP, row.label, start, end, row.base, row.rate, row.due, *row.settlement])
    sheet.append(["请核对计税依据、其他税目、减免、已缴及实际应补退税额。"])
    footer = sheet.max_row
    for row in (1, 2, footer):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
    for cell in (*sheet[1], *sheet[2], *sheet[3]):
        cell.font = Font(bold=True)
    for row in range(4, footer):
        for column in (4, 5):
            sheet.cell(row, column).number_format = "yyyy-mm-dd"
        for column in range(6, 12):
            cell = sheet.cell(row, column)
            cell.number_format = "0.00%" if column == 7 else AMOUNT_FORMAT
            cell.fill = REVIEW_FILL if cell.value is None else PREFILL_FILL
    for letter, width in zip("ABCDEFGHIJK", (8, 10, 14, 17, 17, 17, 10, 15, 15, 15, 19)):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "F4"
    sheet.print_area = f"A1:K{footer}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1


def _mark_official_draft(sheet, title: str) -> None:
    cell = sheet["A1"]
    cell.value = f"{title}\n{DRAFT_NOTICE}"
    alignment = copy(cell.alignment)
    alignment.wrap_text = True
    cell.alignment = alignment
    sheet.row_dimensions[1].height = max(sheet.row_dimensions[1].height or 0, 42)


def _unified_main_draft(workbook, period: str, values: dict[str, Decimal | None]) -> None:
    sheet = workbook.create_sheet("新版增值税主表预填")
    start, end = period_dates(period)
    if OFFICIAL_VAT_MAIN in workbook:
        official = workbook[OFFICIAL_VAT_MAIN]
        _mark_official_draft(official, UNIFIED_TITLE)
        official["A2"] = f"税款所属期间：{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"
        official.print_area = f"A1:R{official.max_row}"
        for code_cell in official["L"]:
            code = _row_code(code_cell.value).upper()
            if code not in UNIFIED_ROWS:
                continue
            amount_cell = official[f"M{code_cell.row}"]
            amount = values.get(code)
            amount_cell.value = amount
            amount_cell.number_format = AMOUNT_FORMAT
            amount_cell.fill = REVIEW_FILL if amount is None else PREFILL_FILL
    sheet.append([DRAFT_NOTICE])
    sheet.append([UNIFIED_TITLE])
    sheet.append(["税款所属期间", f"{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"])
    sheet.append(["纳税人名称（公章）", None, None, "金额单位（元）"])
    sheet.append(["项目类别", "项目", "栏次", GENERAL_CURRENT, REFUND_CURRENT])
    for row in (1, 2):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    sheet.merge_cells("B3:E3")
    groups = {"A": "销售额", "B": "税款计算", "C": "税款缴纳", "D": "附加税费"}
    for code, label in UNIFIED_ROWS.items():
        amount = values.get(code)
        sheet.append([groups[code[1]], label, code, amount, "—" if code.startswith("0D") else None])
        row = sheet.max_row
        cell = sheet.cell(row, 4)
        cell.fill = REVIEW_FILL if amount is None else PREFILL_FILL
        cell.number_format = AMOUNT_FORMAT
    sheet.append(["浅蓝单元格已预填，浅黄单元格及即征即退、附表等资料请人工核对补齐。"])
    sheet.merge_cells(start_row=sheet.max_row, start_column=1, end_row=sheet.max_row, end_column=5)
    for letter, width in zip("ABCDE", (18, 42, 11, 21, 23)):
        sheet.column_dimensions[letter].width = width
    for cell in (*sheet[1], *sheet[2], *sheet[5]):
        cell.font = Font(bold=True)
    sheet["A2"].alignment = Alignment(horizontal="center")
    sheet.freeze_panes = "D6"
    sheet.print_title_rows = "1:5"
    sheet.print_area = f"A1:E{sheet.max_row}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1


def _small_reference(workbook, draft: Draft, amounts: dict) -> None:
    if int(draft.period[:4]) > LEGACY_MAX_YEAR:
        return
    exemption = draft.small_vat_mode == "exempt"
    sales_code = 10 if exemption else 1
    sale_row = f"第 {sales_code} 栏 · {SMALL_ROWS[sales_code]}" if draft.small_vat_detail else "第 1 / 10 栏 · 按本期计税口径确认"
    blank = (None, None)
    sales = (amounts["vat_small_goods_sales"], amounts["vat_small_service_sales"]) if draft.small_vat_detail else blank
    values = {sales_code: sales}
    for code, attr in ((15, "gross"), (16, "relief"), (18, "exempt_tax"), (20, "due")):
        values[code] = tuple(getattr(item, attr) for item in draft.small_vat_detail) if draft.small_vat_detail else blank

    sheet = workbook.create_sheet("小规模增值税主表核对")
    sheet.append(["所属期", "参考表式", "对应栏次", "货物及劳务", "服务、不动产和无形资产", "状态"])
    rows = [(sale_row, sales), *((f"第 {code} 栏 · {SMALL_ROWS[code]}", values[code]) for code in (15, 16, 18, 20)),
            ("发票分类、预缴、应补退和附加税费", blank)]
    for label, (goods, services) in rows:
        status = "复核后填报" if goods is not None and services is not None else "人工填报"
        sheet.append([draft.period, VAT_SMALL_TITLE, label, goods, services, status])
        for column in (4, 5):
            sheet.cell(row=sheet.max_row, column=column).number_format = AMOUNT_FORMAT
    for column, width in zip("ABCDEF", (13, 44, 43, 19, 28, 20)):
        sheet.column_dimensions[column].width = width
    _style_header(sheet)
    _legacy_small_draft(workbook, draft.period, values)


def _legacy_small_draft(workbook, period: str, values: dict[int, tuple[Decimal | None, Decimal | None]]) -> None:
    sheet = workbook.create_sheet("旧版小规模纳税人主表预填")
    start, end = period_dates(period)
    categories = ("货物及劳务", "服务、不动产和无形资产")
    sheet.append([DRAFT_NOTICE])
    sheet.append([VAT_SMALL_TITLE])
    sheet.append(["税款所属期", f"{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"])
    sheet.append(["纳税人名称", None, None, "纳税人识别号", None, "金额单位：元"])
    sheet.append(["项目", "栏次", "本期数", None, "本年累计"])
    sheet.append([None, None, *categories, *categories])
    for code, label in sorted(LEGACY_SMALL_LABELS.items()):
        goods, services = values.get(code, (None, None))
        sheet.append([label, code, goods, services, None, None])
        for cell in sheet[sheet.max_row][2:]:
            cell.number_format = AMOUNT_FORMAT
            cell.fill = REVIEW_FILL if cell.value is None else PREFILL_FILL
    sheet.append(["浅蓝为本期候选金额。请核对发票分类、减免、预缴、应补退和附加税费。"])
    for row in (1, 2, sheet.max_row):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    for span in ("B3:F3", "A5:A6", "B5:B6", "C5:D5", "E5:F5"):
        sheet.merge_cells(span)
    for row in (1, 2, 5, 6):
        for cell in sheet[row]:
            cell.font = Font(bold=True)
    sheet["A2"].alignment = Alignment(horizontal="center")
    for column, width in zip("ABCDEF", (43, 10, 17, 25, 17, 25)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "C7"
    sheet.print_title_rows = "1:6"
    sheet.print_area = f"A1:F{sheet.max_row}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1


def _official_sheet(workbook, title: str, period: str, rows: list[tuple]) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(["所属期", "参考表式", "对应栏次", "候选金额（元）", "状态"])
    for form, item, amount in rows:
        sheet.append([period, form, item, amount, "人工填报" if amount is None else "复核后填报"])
        sheet.cell(row=sheet.max_row, column=4).number_format = AMOUNT_FORMAT
    for letter, width in zip("ABCDE", (13, 42, 52, 20, 19)):
        sheet.column_dimensions[letter].width = width
    _style_header(sheet)


def _prefill_taxpayer(workbook, identity: TaxpayerIdentity) -> None:
    for title, address in ((OFFICIAL_VAT_MAIN, "A3"), (OFFICIAL_VAT_SALES, "A4"), (OFFICIAL_VAT_INPUTS, "A4")):
        if title in workbook and identity.name:
            cell = workbook[title][address]
            cell.value = f"纳税人名称（公章）：{identity.name}"
            cell.fill = PREFILL_FILL
    for title in ("旧版一般纳税人主表预填", "旧版小规模纳税人主表预填", "新版增值税主表预填",
                  "印花税税源预填", "印花税主表预填"):
        if title not in workbook:
            continue
        sheet = workbook[title]
        if title == "新版增值税主表预填":
            sheet["C4"] = "单位：元"
            sheet["D4"] = "纳税人识别号"
            name_cell, number_cell = "B4", "E4"
        elif title == "印花税税源预填":
            sheet.merge_cells("B3:D3")
            sheet.merge_cells("F3:G3")
            name_cell, number_cell = "B3", "F3"
        elif title == "印花税主表预填":
            row = sheet.max_row + 1
            sheet[f"A{row}"] = "纳税人名称"
            sheet[f"F{row}"] = "纳税人识别号"
            sheet.merge_cells(f"B{row}:E{row}")
            sheet.merge_cells(f"G{row}:K{row}")
            sheet.print_area = f"A1:K{row}"
            name_cell, number_cell = f"B{row}", f"G{row}"
        else:
            sheet.merge_cells("B4:C4")
            name_cell, number_cell = "B4", "E4"
        for address, value in ((name_cell, identity.name), (number_cell, identity.number)):
            if value is not None:
                cell = sheet[address]
                cell.value = value
                cell.data_type = "s"
                cell.fill = PREFILL_FILL


def draft_xlsx(draft: Draft, source_layouts: list[str] | None = None) -> bytes:
    use_official = (
        VAT in draft.tax_burden and int(draft.period[:4]) > LEGACY_MAX_YEAR
        and bool(({VAT_GENERAL_UNIFIED, VAT_GENERAL_LEGACY} | SMALL_LAYOUTS) & set(source_layouts or ()))
    )
    if use_official:
        workbook = load_workbook(OFFICIAL_VAT_TEMPLATE, keep_links=False)
        workbook.active.title = OFFICIAL_VAT_MAIN
        sales_template = workbook["附列资料（一）"]
        if draft.small_vat_mode == "exempt" or unified_sales_rates(line.field for line in draft.lines):
            sales_template.title = OFFICIAL_VAT_SALES
        else:
            workbook.remove(sales_template)
        inputs_template = workbook[INPUT_APPENDIX_SHEET]
        if any(line.field == VAT_CARRY_KEYS["input"] for line in draft.lines):
            inputs_template.title = OFFICIAL_VAT_INPUTS
        else:
            workbook.remove(inputs_template)
        summary = workbook.create_sheet("复核状态", 0)
        workbook.active = 0
    else:
        workbook = Workbook()
        summary = workbook.active
        summary.title = "复核状态"
    summary.append(["事项", "内容", "类型"])
    summary.append(["所属期", draft.period])
    summary.append(["状态", "存在预警，待人工复核" if draft.has_risks else "草稿，待人工复核"])
    summary.append(["规则 SHA-256", draft.rule_digest])
    summary.append(["格式", "Excel 复核草稿，供人工核对和填报"])
    summary.append(["账表来源期间", "、".join(draft.ledger_periods)])
    summary.append(["财务资料", "利润表" if draft.ledger_source == PROFIT_SOURCE else "科目余额表"])
    for alert in draft.alerts:
        summary.append([alert.code, alert.message, alert.label])
    summary.append(['底稿分级', draft.review_status])
    summary.append(['分级说明', NOTICE])
    for reason in draft.review_reasons:
        summary.append(['分级原因', reason])
    for item in draft.review_findings:
        if not item.needs_review:
            summary.append([item.code, item.message, '一般提示'])
    for cell in summary['B']:
        cell.alignment = Alignment(wrap_text=True)
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 102
    summary.column_dimensions["C"].width = 16
    _style_header(summary)
    for tax in DUE_FIELDS:
        if tax not in draft.tax_burden:
            continue
        sheet = workbook.create_sheet(f"{tax}草稿")
        sheet.append(["所属期", "栏位编码", "申报项目", "草稿金额（元）", "状态", "底稿分级", "分级原因"])
        sheet.column_dimensions['F'].width = 19
        sheet.column_dimensions['G'].width = 64
        for line in draft.lines:
            if line.tax == tax and not line.audit:
                sheet.append([draft.period, line.field, line.label, line.amount, line.status,
                              line.review_status, '、'.join(line.review_reasons)])
                sheet.cell(sheet.max_row, 7).alignment = Alignment(wrap_text=True)
                sheet.cell(row=sheet.max_row, column=4).number_format = AMOUNT_FORMAT
        for letter, width in zip("ABCDE", (13, 27, 30, 20, 45)):
            sheet.column_dimensions[letter].width = width
        _style_header(sheet)
    if source_layouts:
        _official_review(workbook, draft, source_layouts)
        if draft.taxpayer_identity is not None:
            _prefill_taxpayer(workbook, draft.taxpayer_identity)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
