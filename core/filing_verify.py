"""Compare an already generated draft with independently imported filed values."""

from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
from typing import Literal

from openpyxl import Workbook
from openpyxl.styles import Font

from .filing_workflow import FilingRun, Rules, compile_company_rules, validate_input_taxpayer
from .official_forms import LEGACY_SALES_UNIFIED_RATES, SMALL_ROWS
from .periods import period_dates
from .schema import (
    FORM_BY_KEY, GENERAL_LAYOUTS, LAYOUT_TAX, SMALL_LAYOUTS, VAT, VAT_GENERAL_UNIFIED, VAT_INPUT_TRANSFER, VAT_PAYABLE,
    VAT_SMALL_UNIFIED,
    STAMP_FLAG_LABELS, STAMP_SETTLEMENT_LABELS, VAT_SPECIAL_INVOICE_INPUT,
    VAT_SMALL_LEGACY, VAT_SMALL_THRESHOLD_LABEL, VAT_SMALL_THRESHOLD_SALES, Ledger, Return, field_tax, merge_returns,
)
from .small_vat import HISTORICAL_ONLY, UNIFIED_SMALL_HISTORY
from .tax_executor import Alert, Draft
from .taxpayer import same_taxpayer
from .vat_carry import VAT_CARRY_KEYS, VERIFIED_ADJUSTMENTS

Status = Literal["一致", "金额有差异", "草稿待补", "申报栏位缺失", "税种未提供"]
RESULT_LABELS = {
    "vat_small_historical_gross": "小规模本期应纳税额",
    "vat_small_historical_relief": "小规模本期应纳税额减征额",
    "vat_small_historical_exempt_tax": "小规模本期免税额",
}
LEGACY_SMALL_TAX_ROWS = {15: "gross", 16: "relief", 18: "exempt_tax", 20: "due"}
LEGACY_SMALL_CATEGORIES = {"goods": "货物及劳务", "services": "服务、不动产和无形资产"}
OFFICIAL_SMALL = {
    "vat_small_unified_gross": ("vat_small_gross", "按简易计税方法计算的应纳税额"),
    "vat_small_unified_relief": ("vat_small_relief", "应纳税额减征额"),
    VAT_SMALL_THRESHOLD_SALES: (VAT_SMALL_THRESHOLD_SALES, VAT_SMALL_THRESHOLD_LABEL),
}


@dataclass(frozen=True)
class ComparisonRow:
    tax: str | None
    field: str
    label: str
    draft: Decimal | None
    filed: Decimal | None
    delta: Decimal | None
    status: Status


@dataclass(frozen=True)
class Comparison:
    period: str
    rules_digest: str
    ledger_periods: tuple[str, ...]
    rows: tuple[ComparisonRow, ...]
    alerts: tuple[Alert, ...]

    @property
    def counts(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for row in self.rows:
            counts[row.status] = counts.get(row.status, 0) + 1
        return counts

    @property
    def reconciled(self) -> bool:
        return bool(self.rows) and all(row.status == "一致" for row in self.rows)

    @property
    def passed(self) -> bool:
        return self.reconciled and all(alert.level != "risk" for alert in self.alerts)


def _combine(draft: Draft, returns: list[Return]) -> Return:
    if not returns:
        raise ValueError("请上传同一所属期的已申报税表。")
    same_taxpayer((draft.taxpayer, *(item.taxpayer for item in returns)))
    combined = returns[0]
    for item in returns[1:]:
        combined = merge_returns(combined, item)
    if combined.period != draft.period:
        raise ValueError(f"申报表所属期 {combined.period} 与草稿所属期 {draft.period} 不一致。")
    return combined


def _filed_values(declaration: Return, carry: bool) -> tuple[dict[str, Decimal], dict[str, str]]:
    raw = declaration.amounts
    technical = (VERIFIED_ADJUSTMENTS | {"vat_unified_output"} if carry else set(VAT_CARRY_KEYS.values()))
    actual = {key: value for key, value in raw.items()
              if key not in HISTORICAL_ONLY | UNIFIED_SMALL_HISTORY | technical}
    names = {VAT_PAYABLE: "本期应补（退）税额", **STAMP_SETTLEMENT_LABELS, **STAMP_FLAG_LABELS}
    if VAT_SMALL_UNIFIED in declaration.source_layouts:
        for key, (target, label) in OFFICIAL_SMALL.items():
            if key in raw:
                actual[target] = raw[key]
                names[target] = label
    elif SMALL_LAYOUTS & declaration.source_layouts:
        for key, label in RESULT_LABELS.items():
            pair = (f"{key}_goods", f"{key}_services")
            if all(item in raw for item in pair):
                target = key.replace("_historical_", "_")
                actual[target] = sum((raw[item] for item in pair), Decimal(0))
                names[target] = label
    return actual, names


def compare_filed(draft: Draft, returns: list[Return]) -> Comparison:
    filed = _combine(draft, returns)
    if VAT in draft.tax_burden and (
        (draft.small_vat_mode is None and SMALL_LAYOUTS & filed.source_layouts)
        or (draft.small_vat_mode is not None and GENERAL_LAYOUTS & filed.source_layouts)
    ):
        raise ValueError("草稿与已申报增值税表的纳税人类型不一致。")

    predicted = {line.field: line.amount for line in draft.lines if not line.audit}
    actual, names = _filed_values(filed, VAT_CARRY_KEYS["output"] in predicted)
    for spec in (VAT_INPUT_TRANSFER, VAT_SPECIAL_INVOICE_INPUT):
        if spec.key not in predicted and actual.get(spec.key) == 0:
            actual.pop(spec.key)
    names = {line.field: line.label for line in draft.lines if not line.audit} | names

    if VAT_GENERAL_UNIFIED in filed.source_layouts:
        for prefix, rate in LEGACY_SALES_UNIFIED_RATES.items():
            for kind in ("sales", "output"):
                if f"vat_unified_{kind}_{rate}" in predicted:
                    predicted.pop(f"{prefix}_{kind}", None)
    if VAT_SMALL_UNIFIED in filed.source_layouts:
        # The new main table reports total sales and has no old-form exempt-tax field.
        sales_fields = ("vat_small_goods_sales", "vat_small_service_sales")
        if all(key in predicted for key in sales_fields):
            values = [predicted.pop(key) for key in sales_fields]
            predicted["vat_small_total_sales"] = sum(values, Decimal(0)) if None not in values else None
        predicted.pop("vat_small_exempt_tax", None)
    elif VAT_SMALL_LEGACY in filed.source_layouts:
        detail = dict(zip(LEGACY_SMALL_CATEGORIES, draft.small_vat_detail or ()))
        for row, attr in LEGACY_SMALL_TAX_ROWS.items():
            for category, label in LEGACY_SMALL_CATEGORIES.items():
                field = f"vat_small_row_{row}_{category}"
                key = f"vat_small_historical_{attr}_{category}"
                names[field] = f"第 {row} 栏 · {SMALL_ROWS[row]} · {label}"
                amounts = detail.get(category)
                predicted[field] = getattr(amounts, attr) if amounts is not None else None
                if key in filed.amounts:
                    actual[field] = filed.amounts[key]
    taxes_filed = {filed_tax(filed, field) for field in actual}
    if not (taxes_filed & draft.tax_burden.keys()):
        raise ValueError("已申报文件与草稿没有共同税种。")
    rows = []
    for field in predicted.keys() | actual.keys():
        tax = filed_tax(filed, field)
        proposed = predicted.get(field)
        reported = actual.get(field) if field not in STAMP_FLAG_LABELS else None
        delta = proposed - reported if proposed is not None and reported is not None else None
        if delta is not None:
            status: Status = "一致" if delta == 0 else "金额有差异"
        elif field in actual:
            status = "草稿待补"
        else:
            status = "申报栏位缺失" if tax in taxes_filed else "税种未提供"
        spec = FORM_BY_KEY.get(field)
        label = names.get(field) or (spec.label if spec else field)
        rows.append(ComparisonRow(tax, field, label, proposed, reported, delta, status))
    rows.sort(key=lambda row: (row.tax or "", row.field))
    return Comparison(draft.period, draft.rule_digest, draft.ledger_periods, tuple(rows), tuple(draft.alerts))


def filed_tax(form: Return, key: str) -> str | None:
    return form.tax_by_field.get(key) or field_tax(key)


def split_filed(form: Return, taxes: set[str]) -> Return | None:
    selected = {field: amount for field, amount in form.amounts.items()
                if filed_tax(form, field) in taxes}
    if not selected:
        return None
    return Return(form.period, selected, frozenset(layout for layout in form.source_layouts if LAYOUT_TAX[layout] in taxes),
                  {key: tax for key, tax in form.tax_by_field.items() if key in selected}, form.taxpayer)


def compile_blind_rules(historical: list[Ledger], declarations: list[Return], current: list[Ledger], *, offline: bool) -> Rules:
    if not current:
        raise ValueError("请上传留出期财务账表。")
    validate_input_taxpayer((*historical, *declarations, *current), ())
    cutoff = min(period_dates(ledger.period)[0] for ledger in current)
    overlap = {report.period for report in (*historical, *declarations) if period_dates(report.period)[1] >= cutoff}
    if overlap:
        raise ValueError(f"历史训练资料必须早于留出账表。请移出重叠或之后的期间：{'、'.join(sorted(overlap))}。")
    return compile_company_rules(historical, declarations, offline=offline)


@dataclass(frozen=True)
class RunComparison:
    comparisons: tuple[tuple[Draft, Comparison], ...]
    notices: tuple[str, ...]

    @property
    def passed(self) -> bool:
        return bool(self.comparisons) and not self.notices and all(report.passed for _, report in self.comparisons)


def compare_run(run: FilingRun, declarations: list[Return]) -> RunComparison:
    by_period: dict[str, list[Draft]] = {}
    for item in run.drafts:
        by_period.setdefault(item.draft.period, []).append(item.draft)
    filed_by_period: dict[str, list[Return]] = {}
    for declaration in declarations:
        filed_by_period.setdefault(declaration.period, []).append(declaration)
    missing = filed_by_period.keys() - by_period.keys()
    if missing and not filed_by_period.keys() & by_period.keys():
        raise ValueError(f"以下已申报期间没有可对照的草稿：{'、'.join(sorted(missing))}。{' '.join(run.notices)}")
    comparisons = []
    unsupported = set()
    unverified = set()
    for period in sorted(by_period):
        filed = filed_by_period.get(period, [])
        modeled_taxes = {tax for draft in by_period[period] for tax in draft.tax_burden}
        available_taxes = {filed_tax(form, key) for form in filed for key in form.amounts}
        unverified.update((period, tax) for tax in modeled_taxes - available_taxes)
        unsupported.update((period, key) for form in filed for key in form.amounts
                           if filed_tax(form, key) not in modeled_taxes)
        for draft in by_period[period]:
            forms = [selected for form in filed if (selected := split_filed(form, set(draft.tax_burden))) is not None]
            if forms:
                comparisons.append((draft, compare_filed(draft, forms)))
    if not comparisons:
        raise ValueError("未找到税种和所属期均匹配的申报草稿。")
    notices = (
        *(f"[UNMATCHED_TAX] {period} 已申报栏位 {key} 未找到对应税种的草稿。" for period, key in sorted(unsupported)),
        *(f"[UNMATCHED_PERIOD] {period} 已申报表缺少对应期间的草稿。" for period in sorted(missing)),
        *(f"[UNVERIFIED_DRAFT] {period} {tax}草稿缺少对应的已申报表。" for period, tax in sorted(unverified)),
        *(f"[PERIOD_INPUT] {notice}" for notice in run.notices),
    )
    return RunComparison(tuple(comparisons), notices)


def comparison_xlsx(comparison: Comparison) -> bytes:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "验收摘要"
    summary.append(["事项", "内容", "类型"])
    summary.append(["所属期", comparison.period])
    summary.append(["账表来源期间", "、".join(comparison.ledger_periods)])
    summary.append(["规则 SHA-256", comparison.rules_digest])
    summary.append(["金额对照", "全部可比栏位一致且无缺项" if comparison.reconciled else "有差异或覆盖缺口"])
    summary.append(["逐栏验收", "通过" if comparison.passed else "待复核"])
    for status, count in comparison.counts.items():
        summary.append([status, count])
    for alert in comparison.alerts:
        summary.append([alert.code, alert.message, alert.label])
    detail = workbook.create_sheet("申报金额对照")
    detail.append(["税种", "栏位编码", "栏位名称", "草稿（元）", "已申报（元）", "差额（元）", "结果"])
    for item in comparison.rows:
        detail.append([item.tax, item.field, item.label, item.draft, item.filed, item.delta, item.status])
        for cell in detail[detail.max_row][:3]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
        for cell in detail[detail.max_row][3:6]:
            cell.number_format = "#,##0.00"
    summary.column_dimensions["A"].width = 25
    summary.column_dimensions["B"].width = 90
    summary.column_dimensions["C"].width = 16
    for code, width in zip("ABCDEFG", (14, 32, 43, 18, 18, 18, 18)):
        detail.column_dimensions[code].width = width
    for sheet in (summary, detail):
        sheet.freeze_panes = "A2"
        for cell in sheet[1]:
            cell.font = Font(bold=True)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()
