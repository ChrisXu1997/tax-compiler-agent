"""Versioned input and rule models for the demonstration form."""

from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field, replace
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
import re
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

from .formula import rate_formula
from .periods import MONTHS_PER_QUARTER, open_quarter_months
from .taxpayer import FINGERPRINT_PATTERN, TaxpayerIdentity, same_taxpayer

SCHEMA_VERSION = 1
MIN_HISTORY = 4
MAX_HISTORY = 12
STAMP = "印花税"
VAT = "增值税"
DRAFT_NOTICE = "TaxCompiler-Agent 申报草稿 · 复核后填报"
CENT = Decimal("0.01")
MONEY_LIMIT = Decimal("1000000000000")
REVENUE_PREFIXES = ("6001", "6051")
PROFIT_REVENUE = "pl_revenue"
PROFIT_REVENUE_LABEL = "利润表营业收入"
LEDGER_SOURCE = "ledger"
PROFIT_SOURCE = "profit"
SourceKind = Literal["ledger", "profit"]
BURDEN_THRESHOLD = Decimal("0.20")
MATCH_LIMIT_SUFFIX = "_match_limit"
MAX_RULE_ALTERNATIVES = 12
FIT_TOLERANCE = Decimal("0.02")
MAX_LEDGER_ACCOUNTS = 2000
PERIOD_PATTERN = r"[1-9][0-9]{3}(?:Q[1-4]|M(?:0[1-9]|1[0-2]))"
ACCOUNT_PATTERN = r"[0-9]{4,24}(?:\.[0-9]{1,8})*"


class ReportTypeNotFound(ValueError):
    """The document has no recognizable report of the requested kind."""


def money(amount: Decimal) -> Decimal:
    return amount.quantize(CENT, rounding=ROUND_HALF_UP)


def legacy_sales_match(amounts: Mapping[str, Decimal | None]) -> bool | None:
    main = amounts.get("vat_carry_output")
    goods = amounts.get("vat_goods_output")
    services = amounts.get("vat_service_output")
    if main is None or goods is None or services is None:
        return None
    return abs(main - goods - services) <= FIT_TOLERANCE


def legacy_sales_has_other_scope(fields: Iterable[str]) -> bool:
    return any(key.startswith(("vat_sales_row_", "vat_sales_deduction_")) or key == "vat_main_refund_project"
               for key in fields)


def parse_amount(value: object, *, decimal_shift: int = 0) -> Decimal:
    if isinstance(value, bool) or not isinstance(value, (str, float, int, Decimal)):
        raise ValueError("金额必须为十进制数值。")
    text = str(value).strip()
    if len(text) > 48:
        raise ValueError("金额超出允许范围。")
    if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", text):
        text = text.replace(",", "")
    try:
        amount = Decimal(text)
        if decimal_shift and amount.is_finite():
            sign, digits, exponent = amount.as_tuple()
            amount = Decimal((sign, digits, exponent + decimal_shift))
    except InvalidOperation as exc:
        raise ValueError("金额必须为十进制数值。") from exc
    if not amount.is_finite() or amount.copy_abs() > MONEY_LIMIT:
        raise ValueError("金额超出允许范围。")
    rounded = money(amount)
    if rounded != amount:
        raise ValueError("金额最多保留两位小数。")
    return rounded


def account_ref(code: str, side: str) -> str:
    return f"a_{code.replace('.', '_')}_{side}"


def form_ref(field: str) -> str:
    return f"f_{field}"


def is_vat_credit_balance(code: str, name: str) -> bool:
    label = re.sub(r"[\s\-—–/()（）]", "", name)
    return code.startswith("2221") and label.endswith(("增值税留抵税额", "增值税期末留抵税额"))


@dataclass(frozen=True)
class Account:
    code: str
    name: str
    debit: Decimal
    credit: Decimal


@dataclass(frozen=True)
class Ledger:
    period: str
    accounts: dict[str, Account]
    source_periods: tuple[str, ...] = ()
    source_kind: SourceKind = LEDGER_SOURCE
    cumulative: bool = False
    incomplete_accounts: dict[str, tuple[str, ...]] = field(default_factory=dict)
    taxpayer: str | None = None
    taxpayer_identity: TaxpayerIdentity | None = field(default=None, compare=False, repr=False)
    opening_balances: dict[str, Decimal] = field(default_factory=dict)
    opening_source_period: str | None = None

    def revenue(self) -> Decimal:
        if self.source_kind == PROFIT_SOURCE:
            return self.accounts[PROFIT_REVENUE].credit
        return sum(
            (row.credit - row.debit for row in self.accounts.values()
             if row.code.startswith(REVENUE_PREFIXES)),
            Decimal(0),
        )

    def incomplete_revenue(self) -> str:
        return "、".join(f"{code}（缺 {'、'.join(months)}）"
                        for code, months in sorted(self.incomplete_accounts.items())
                        if code.startswith(REVENUE_PREFIXES))


LedgerSnapshot = dict[str, tuple[str, Decimal, Decimal]]


def ledger_snapshot(ledger: Ledger) -> LedgerSnapshot:
    return {item.code: (item.name, item.debit, item.credit) for item in ledger.accounts.values()}


def ledger_from_snapshot(
    period: str, snapshot: LedgerSnapshot, *, cumulative: bool = True, source_kind: SourceKind = LEDGER_SOURCE,
    opening_balances: Mapping[str, Decimal] | None = None,
) -> Ledger:
    if source_kind == PROFIT_SOURCE:
        valid_accounts = (set(snapshot) == {PROFIT_REVENUE}
                          and snapshot[PROFIT_REVENUE][0] == PROFIT_REVENUE_LABEL
                          and snapshot[PROFIT_REVENUE][1] == 0)
    else:
        valid_accounts = all(len(code) <= 48 and re.fullmatch(ACCOUNT_PATTERN, code) and name.strip()
                             and len(name) <= 160 for code, (name, _, _) in snapshot.items())
    if (not re.fullmatch(PERIOD_PATTERN, period) or not 1 <= len(snapshot) <= MAX_LEDGER_ACCOUNTS
            or not valid_accounts):
        raise ValueError("财务资料快照的期间或科目信息无效。")
    opening = {}
    for code, amount in (opening_balances or {}).items():
        if (source_kind != LEDGER_SOURCE or code not in snapshot or not is_vat_credit_balance(code, snapshot[code][0])
                or amount < 0):
            raise ValueError("财务资料快照的期初留抵信息无效。")
        opening[code] = parse_amount(amount)
    return Ledger(period, {code: Account(code, name, parse_amount(debit), parse_amount(credit))
                           for code, (name, debit, credit) in snapshot.items()},
                  cumulative=cumulative, source_kind=source_kind, opening_balances=opening)


@dataclass(frozen=True)
class Return:
    period: str
    amounts: dict[str, Decimal]
    source_layouts: frozenset[str] = frozenset()
    tax_by_field: dict[str, str] = field(default_factory=dict)
    taxpayer: str | None = None


VAT_GENERAL_LEGACY = "vat_general_legacy"
VAT_SALES_LEGACY = "vat_sales_legacy"
VAT_SMALL_LEGACY = "vat_small_legacy"
VAT_GENERAL_UNIFIED = "vat_general_unified"
VAT_SMALL_UNIFIED = "vat_small_unified"
SMALL_LAYOUTS = {VAT_SMALL_LEGACY, VAT_SMALL_UNIFIED}
GENERAL_MAIN_LAYOUTS = {VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED}
GENERAL_LAYOUTS = GENERAL_MAIN_LAYOUTS | {VAT_SALES_LEGACY}
STAMP_SOURCE = "stamp_source"
STAMP_MAIN = "stamp_main"
LAYOUT_TAX = {
    VAT_GENERAL_LEGACY: VAT, VAT_SALES_LEGACY: VAT, VAT_SMALL_LEGACY: VAT,
    VAT_GENERAL_UNIFIED: VAT, VAT_SMALL_UNIFIED: VAT,
    STAMP_SOURCE: STAMP, STAMP_MAIN: STAMP,
}
OFFICIAL_LAYOUTS = set(LAYOUT_TAX)
SmallMode = Literal["reduced", "full", "exempt", "review"]


@dataclass(frozen=True)
class StampTopic:
    label: str
    base: str
    due: str
    rate: Decimal

    def settlement_field(self, suffix: str) -> str:
        return f"{self.due.removesuffix('_due')}_{suffix}"


STAMP_GOODS = StampTopic("买卖合同", "stamp_goods_base", "stamp_goods_due", Decimal("0.0003"))
STAMP_RENT = StampTopic("租赁合同", "stamp_rent_base", "stamp_rent_due", Decimal("0.001"))
STAMP_TOPICS = (STAMP_GOODS, STAMP_RENT)


def is_stamp_purchase_basis(code: str, name: str) -> bool:
    """Recognize an explicit contract tax basis on a purchasing account."""
    return code.startswith(("1401", "1402", "1403", "1405")) and bool(re.search(
        r"(?:采购|购货)合同.*(?:计税依据|计税金额)|(?:印花税|计税依据|计税金额).*?(?:采购|购货)合同", name,
    ))


STAMP_TOPIC_FIELDS = frozenset(key for topic in STAMP_TOPICS for key in (topic.base, topic.due))
STAMP_SETTLEMENT_COLUMNS = {"remission": "减免税额", "paid": "已缴税额", "payable": "应补（退）税额"}
STAMP_SETTLEMENT_LABELS = {
    topic.settlement_field(key): f"{topic.label} · {label}"
    for topic in STAMP_TOPICS for key, label in STAMP_SETTLEMENT_COLUMNS.items()
}
STAMP_FLAG_LABELS = {
    "stamp_main_other_items": "印花税主表其他税目",
    "stamp_source_other_items": "印花税税源其他税目",
    "stamp_main_remission": "印花税主表减免待核对",
    "stamp_source_remission": "印花税税源减免待核对",
    "stamp_main_paid": "印花税主表已缴税额待核对",
    "stamp_main_settlement_partial": "印花税主表部分结算金额缺失",
}


def stamp_topics(fields: Iterable[str]) -> tuple[StampTopic, ...]:
    keys = set(fields)
    return tuple(topic for topic in STAMP_TOPICS if topic.base in keys or topic.due in keys)


def stamp_due_total(amounts: Mapping[str, Decimal | None]) -> Decimal | None:
    values = [amounts.get(topic.due) for topic in stamp_topics(amounts)]
    return sum(value for value in values if value is not None) if values and None not in values else None


def merge_returns(prior: Return, extra: Return) -> Return:
    if prior.period != extra.period:
        raise ValueError("只能合并同一期间的历史申报表。")
    taxpayer = same_taxpayer((prior.taxpayer, extra.taxpayer))
    stamp_layouts = {STAMP_MAIN, STAMP_SOURCE}
    complementary = (
        (prior.source_layouts & stamp_layouts) | (extra.source_layouts & stamp_layouts) == stamp_layouts
        and not prior.source_layouts & extra.source_layouts
        and bool(prior.source_layouts & stamp_layouts)
        and bool(extra.source_layouts & stamp_layouts)
    )
    for field in sorted(prior.amounts.keys() & extra.amounts.keys()):
        if not complementary or field not in STAMP_TOPIC_FIELDS:
            raise ValueError(f"{prior.period}历史申报栏位重复。{field}。")
        if prior.amounts[field] != extra.amounts[field]:
            raise ValueError(f"{prior.period}印花税申报主表与税源明细金额不一致。{field}。")
    amounts = prior.amounts | extra.amounts
    layouts = prior.source_layouts | extra.source_layouts
    if {VAT_GENERAL_LEGACY, VAT_SALES_LEGACY} <= layouts:
        if not legacy_sales_has_other_scope(amounts) and legacy_sales_match(amounts) is False:
            raise ValueError(f"{prior.period}增值税主表销项税额与销售附表的合计不一致。")
    return Return(prior.period, amounts, layouts,
                  prior.tax_by_field | extra.tax_by_field, taxpayer)


@dataclass(frozen=True)
class FieldSpec:
    key: str
    label: str
    tax: str
    account_prefixes: tuple[str, ...] = ()
    sides: tuple[str, ...] = ("credit",)
    form_sources: tuple[str, ...] = ()
    tax_rate: bool = False
    audit: bool = False
    allow_zero: bool = False
    account_name_pattern: str | None = None
    direct_account: bool = False
    fixed_rate: Decimal | None = None


VAT_LEGACY_SALES_FORM = (
    FieldSpec("vat_goods_sales", "货物及加工修理修配劳务销售额", VAT, REVENUE_PREFIXES, ("credit", "debit")),
    FieldSpec("vat_service_sales", "服务等销售额", VAT, REVENUE_PREFIXES, ("credit", "debit")),
    FieldSpec("vat_goods_output", "货物销项税额", VAT,
              form_sources=("vat_goods_sales",), tax_rate=True),
    FieldSpec("vat_service_output", "服务等销项税额", VAT,
              form_sources=("vat_service_sales",), tax_rate=True),
)
STAMP_FORM = {
    STAMP_GOODS: (
        FieldSpec(STAMP_GOODS.base, "买卖合同计税依据", STAMP, REVENUE_PREFIXES, ("credit", "debit")),
        FieldSpec(STAMP_GOODS.due, "买卖合同应纳印花税", STAMP,
                  form_sources=(STAMP_GOODS.base,), tax_rate=True, fixed_rate=STAMP_GOODS.rate),
    ),
    STAMP_RENT: (
        FieldSpec(STAMP_RENT.base, "租赁合同计税依据", STAMP,
                  (*REVENUE_PREFIXES, "6401", "6402", "6601", "6602"), ("debit", "credit"),
                  account_name_pattern=r"^(?!.*融资租赁).*(?:租金|房租|租赁(?:收入|费|支出))", direct_account=True),
        FieldSpec(STAMP_RENT.due, "租赁合同应纳印花税", STAMP,
                  form_sources=(STAMP_RENT.base,), tax_rate=True, fixed_rate=STAMP_RENT.rate),
    ),
}
STAMP_AUDIT = FieldSpec("stamp_booked", "印花税账载复核金额", STAMP, ("6403", "6601", "6602", "6603"),
                        ("debit", "credit"), audit=True)
VAT_OUTPUT_AUDIT = FieldSpec(
    "vat_booked_output", "增值税账载销项税额", VAT, ("2221",), ("credit",), audit=True, direct_account=True,
    account_name_pattern=r"^(?!.*(?:即征即退|销项税额抵减|待转销项|简易计税|查补)).*销项税额$",
)
STAMP_SETTLEMENT_FORM = {}
for topic in STAMP_TOPICS:
    relief_key, paid_key, payable_key = (topic.settlement_field(key) for key in STAMP_SETTLEMENT_COLUMNS)
    account_prefix = rf"^(?=.*印花税)(?=.*{re.escape(topic.label)})(?!.*(?:待|预计|上期|以前|滞纳))"
    STAMP_SETTLEMENT_FORM[topic] = (
        FieldSpec(relief_key, STAMP_SETTLEMENT_LABELS[relief_key], STAMP, ("2221",), ("debit",),
                  direct_account=True, account_name_pattern=account_prefix + r"(?=.*本期)(?=.*减免)"),
        FieldSpec(paid_key, STAMP_SETTLEMENT_LABELS[paid_key], STAMP, ("2221",), ("debit",),
                  direct_account=True, account_name_pattern=account_prefix + r"(?=.*本期)(?=.*已缴)"),
        FieldSpec(payable_key, STAMP_SETTLEMENT_LABELS[payable_key], STAMP, form_sources=(topic.due, relief_key, paid_key)),
    )


def stamp_payable_formula(spec: FieldSpec) -> str:
    return " - ".join(form_ref(key) for key in spec.form_sources)
VAT_STANDARD_FORM = (
    *VAT_LEGACY_SALES_FORM,
    FieldSpec("vat_input_tax", "可抵扣进项税额", VAT, ("2221",), ("debit",)),
    FieldSpec("vat_due", "增值税应纳税额", VAT,
              form_sources=("vat_goods_output", "vat_service_output", "vat_input_tax")),
)
FORM = (*STAMP_FORM[STAMP_GOODS], *VAT_STANDARD_FORM, STAMP_AUDIT)
SMALL_FORM = (
    FieldSpec("vat_small_goods_sales", "小规模货物及劳务销售额", VAT, REVENUE_PREFIXES,
              ("credit", "debit"), allow_zero=True),
    FieldSpec("vat_small_service_sales", "小规模服务、不动产和无形资产销售额", VAT, REVENUE_PREFIXES,
              ("credit", "debit"), allow_zero=True),
)
UNIFIED_SMALL_FORM = (
    FieldSpec("vat_small_total_sales", "小规模全部销售额", VAT, REVENUE_PREFIXES, ("credit", "debit")),
)
VAT_UNIFIED_SALES = FieldSpec("vat_unified_sales", "全部销售额", VAT, REVENUE_PREFIXES, ("credit", "debit"))
UNIFIED_GENERAL_RATES = {"13": Decimal("0.13"), "9": Decimal("0.09"), "6": Decimal("0.06")}
UNIFIED_GENERAL_SALES_FORM = {rate: (
    FieldSpec(f"vat_unified_sales_{rate}", f"一般计税 {rate}% 销售额", VAT, REVENUE_PREFIXES, ("credit", "debit")),
    FieldSpec(f"vat_unified_output_{rate}", f"一般计税 {rate}% 销项税额", VAT,
              form_sources=(f"vat_unified_sales_{rate}",), tax_rate=True),
) for rate in UNIFIED_GENERAL_RATES}


def unified_sales_rates(fields: Iterable[str]) -> frozenset[str]:
    declared = set(fields)
    return frozenset(rate for rate, specs in UNIFIED_GENERAL_SALES_FORM.items()
                     if any(spec.key in declared for spec in specs))


def unified_sales_components(rates: frozenset[str]) -> tuple[str, ...]:
    return tuple(specs[0].key for rate, specs in UNIFIED_GENERAL_SALES_FORM.items() if rate in rates)


def unified_sales_sum_formula(components: tuple[str, ...]) -> str:
    return " + ".join(form_ref(key) for key in components)


def unified_sales_match(amounts: Mapping[str, Decimal | None]) -> bool | None:
    rates = unified_sales_rates(amounts)
    if not rates:
        return None
    pairs = (
        (amounts.get("vat_unified_sales"), [amounts.get(f"vat_unified_sales_{rate}") for rate in rates]),
        (amounts.get("vat_carry_output", amounts.get("vat_unified_output")),
         [amounts.get(f"vat_unified_output_{rate}") for rate in rates]),
    )
    checks = [abs(main - sum(detail)) <= FIT_TOLERANCE for main, detail in pairs
              if main is not None and None not in detail]
    return all(checks) if len(checks) == len(pairs) or False in checks else None
VAT_PREPAYMENT = FieldSpec(
    "vat_prepayment", "本期抵减预缴税额", VAT, ("2221",), ("debit", "credit"),
    account_name_pattern=r"^(?!.*(?:未抵减|待抵减)).*(?:抵减预缴税额|抵减预缴增值税|预缴增值税抵减|已抵减预缴)",
    direct_account=True,
)
VAT_PAYABLE = "vat_payable"
VAT_INPUT_TRANSFER = FieldSpec(
    "vat_input_transfer", "进项税额转出", VAT, ("2221",), ("credit",),
    account_name_pattern=r"^(?!.*即征即退).*进项税额转出", direct_account=True,
)
VAT_SPECIAL_INVOICE_INPUT = FieldSpec(
    "vat_special_invoice_input", "增值税专用发票进项税额", VAT, ("2221",), ("debit",),
    account_name_pattern=r"^(?!.*(?:即征即退|待认证|待抵扣|农产品)).*(?:进项税额.*专用发票|专用发票.*进项税额)",
    direct_account=True,
)
VAT_SMALL_THRESHOLD_SALES = "vat_small_unified_threshold_sales"
VAT_SMALL_THRESHOLD_LABEL = "未达起征点免税销售额"
UNIFIED_GENERAL_FORM = (
    VAT_UNIFIED_SALES,
    FieldSpec("vat_unified_output", "本期销项税额", VAT, ("2221", *REVENUE_PREFIXES), ("credit", "debit")),
    FieldSpec("vat_input_tax", "实际抵扣税额", VAT, ("2221",), ("debit",), allow_zero=True),
    FieldSpec("vat_due", "增值税应纳税额合计", VAT, form_sources=("vat_unified_output", "vat_input_tax")),
)
VAT_CARRY_FORM = (
    FieldSpec("vat_carry_output", "销项税额", VAT, ("2221", *REVENUE_PREFIXES), ("credit", "debit"), allow_zero=True),
    FieldSpec("vat_current_input", "本期进项税额", VAT, ("2221",), ("debit",), allow_zero=True),
)
FORM_BY_KEY = {item.key: item for item in (
    *UNIFIED_GENERAL_FORM, *(spec for specs in UNIFIED_GENERAL_SALES_FORM.values() for spec in specs),
    *FORM, *SMALL_FORM, *UNIFIED_SMALL_FORM, *VAT_CARRY_FORM,
    VAT_PREPAYMENT, VAT_INPUT_TRANSFER, VAT_SPECIAL_INVOICE_INPUT, VAT_OUTPUT_AUDIT, *STAMP_FORM[STAMP_RENT],
    *(spec for specs in STAMP_SETTLEMENT_FORM.values() for spec in specs),
)}
DUE_FIELDS = {STAMP: STAMP_GOODS.due, VAT: "vat_due"}


def account_matches(spec: FieldSpec, code: str, name: str) -> bool:
    if code == PROFIT_REVENUE:
        return spec.account_name_pattern is None and set(REVENUE_PREFIXES) <= set(spec.account_prefixes)
    return code.startswith(spec.account_prefixes) and (
        spec.account_name_pattern is None or bool(re.search(spec.account_name_pattern, name))
    )


def filing_fields(
    taxes, layouts, *, carry: bool = False, carry_sales: bool = False, prepayment: bool = False,
    input_transfer: bool = False, unified_rates: frozenset[str] = frozenset(),
    aggregate_sales: bool = False, special_invoice_input: bool = False, vat_output_audit: bool = False,
    stamp_scope: tuple[StampTopic, ...] = (STAMP_GOODS,),
    stamp_settlement: frozenset[str] = frozenset(),
) -> tuple[FieldSpec, ...]:
    if carry:
        fields = (*VAT_CARRY_FORM, VAT_INPUT_TRANSFER) if input_transfer else VAT_CARRY_FORM
        if VAT_GENERAL_UNIFIED in layouts:
            if carry_sales:
                fields = (VAT_UNIFIED_SALES, *fields)
        elif carry_sales and VAT_SALES_LEGACY in layouts:
            fields = (*VAT_LEGACY_SALES_FORM, *fields)
        if prepayment and GENERAL_MAIN_LAYOUTS & set(layouts):
            fields = (*fields, VAT_PREPAYMENT)
    elif VAT_SMALL_UNIFIED in layouts:
        fields = (*UNIFIED_SMALL_FORM, VAT_PREPAYMENT) if prepayment else UNIFIED_SMALL_FORM
    elif VAT_SMALL_LEGACY in layouts:
        fields = SMALL_FORM
    elif VAT_GENERAL_UNIFIED in layouts:
        fields = UNIFIED_GENERAL_FORM
    else:
        fields = VAT_STANDARD_FORM
    detail = tuple(spec for rate, specs in UNIFIED_GENERAL_SALES_FORM.items() if rate in unified_rates for spec in specs
                   ) if VAT_GENERAL_UNIFIED in layouts else ()
    if special_invoice_input and VAT_GENERAL_UNIFIED in layouts:
        detail = (*detail, VAT_SPECIAL_INVOICE_INPUT)
    contracts = tuple(spec for topic in stamp_scope for spec in STAMP_FORM[topic])
    if STAMP_MAIN in layouts:
        contracts += tuple(spec for topic in stamp_scope for spec in STAMP_SETTLEMENT_FORM[topic]
                           if spec.key in stamp_settlement)
    audit = (STAMP_AUDIT,) if stamp_scope == (STAMP_GOODS,) else ()
    if vat_output_audit and not (carry or SMALL_LAYOUTS & set(layouts) or VAT_GENERAL_UNIFIED in layouts):
        audit = (*audit, VAT_OUTPUT_AUDIT)
    if aggregate_sales:
        total = replace(VAT_UNIFIED_SALES, form_sources=unified_sales_components(unified_rates))
        fields = (*detail, *(total if spec == VAT_UNIFIED_SALES else spec for spec in fields))
        detail = ()
    form = (*contracts, *fields, *detail, *audit)
    return tuple(spec for spec in form if spec.tax in taxes)


def field_tax(key: str) -> str | None:
    if key in FORM_BY_KEY:
        return FORM_BY_KEY[key].tax
    if key.startswith("stamp_"):
        return STAMP
    if key.startswith("vat_"):
        return VAT
    return None


def target_key(spec: FieldSpec) -> str:
    return STAMP_GOODS.due if spec == STAMP_AUDIT else spec.key


class RuleModel(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)


class HistoricalCheck(RuleModel):
    period: str = Field(pattern=f"^{PERIOD_PATTERN}$")
    expected: Decimal
    calculated: Decimal


def accepts_company_formula(spec: FieldSpec) -> bool:
    """Only accounting bases may use a private mapping. Keep statutory dependencies intact."""
    return (not (spec.direct_account or spec.audit or spec.form_sources or spec.tax_rate)
            and (spec.key == STAMP_GOODS.base or spec.key in {item.key for item in (
                *VAT_LEGACY_SALES_FORM, *SMALL_FORM, *UNIFIED_SMALL_FORM, VAT_UNIFIED_SALES,
                *(pair[0] for pair in UNIFIED_GENERAL_SALES_FORM.values()),
            )}))


class Rule(RuleModel):
    field: str
    company_weights: dict[str, Decimal] | None = Field(default=None, min_length=1, max_length=8)
    formula: str = Field(min_length=1, max_length=512)
    tax_rate: Decimal | None
    confidence: float = Field(ge=0, le=1)
    explanation: str = Field(min_length=1, max_length=600)
    candidate_count: int = Field(ge=1)
    loo_max_error: Decimal = Field(ge=0)
    backtest: list[HistoricalCheck]
    alternatives: list[str] | None = Field(default=None, max_length=MAX_RULE_ALTERNATIVES)


class MonthlySnapshot(RuleModel):
    cumulative: bool
    accounts: LedgerSnapshot
    opening_balances: dict[str, Decimal] = Field(default_factory=dict, max_length=MAX_LEDGER_ACCOUNTS)

    @classmethod
    def capture(cls, ledger: Ledger) -> "MonthlySnapshot":
        return cls(cumulative=ledger.cumulative, accounts=ledger_snapshot(ledger), opening_balances=ledger.opening_balances)

    def restore(self, period: str, *, source_kind: SourceKind = LEDGER_SOURCE) -> Ledger:
        return ledger_from_snapshot(period, self.accounts, cumulative=self.cumulative, source_kind=source_kind,
                                    opening_balances=self.opening_balances)


class VATOpeningEvidence(RuleModel):
    account: str = Field(pattern=f"^{ACCOUNT_PATTERN}$", max_length=48)
    backtest: list[HistoricalCheck] = Field(min_length=MIN_HISTORY, max_length=MAX_HISTORY)


class RuleSet(RuleModel):
    schema_version: int
    compiler: str = Field(min_length=1, max_length=200)
    periods: list[str] = Field(min_length=MIN_HISTORY, max_length=MAX_HISTORY)
    account_catalog: dict[str, str]
    inactive_revenue_accounts: list[str] = Field(default_factory=list, max_length=MAX_LEDGER_ACCOUNTS)
    burden_threshold: Decimal = Field(gt=0, le=1)
    historical_tax_burden: dict[str, Decimal | None]
    rules: list[Rule] = Field(max_length=len(FORM_BY_KEY))
    unresolved_fields: list[str] = Field(max_length=len(FORM_BY_KEY))
    historical_unmapped_fields: list[str] = Field(default_factory=list)
    source_layouts: list[str] = Field(default_factory=list)
    small_vat_mode: SmallMode | None = None
    ledger_source: SourceKind = LEDGER_SOURCE
    profit_snapshots: dict[str, Decimal] = Field(default_factory=dict)
    vat_filed_closing: Decimal | None = None
    vat_opening_evidence: VATOpeningEvidence | None = None
    cumulative_ledger: dict[str, LedgerSnapshot] = Field(default_factory=dict, max_length=2)
    taxpayer: str | None = Field(default=None, pattern=f"^{FINGERPRINT_PATTERN}$")
    open_quarter: dict[str, MonthlySnapshot] = Field(default_factory=dict, max_length=MONTHS_PER_QUARTER)

    def uses_vat_sales_sum(self) -> bool:
        if VAT_GENERAL_UNIFIED not in self.source_layouts:
            return False
        rates = unified_sales_rates([*self.unresolved_fields, *(rule.field for rule in self.rules)])
        components = unified_sales_components(rates)
        return len(components) >= 2 and any(
            rule.field == VAT_UNIFIED_SALES.key and rule.formula == unified_sales_sum_formula(components)
            for rule in self.rules
        )

    def form(self) -> tuple[FieldSpec, ...]:
        # Older carry rule files can omit the sales fields completely.
        declared = set(self.unresolved_fields) | {rule.field for rule in self.rules}
        carry_sales = bool(declared & {VAT_UNIFIED_SALES.key, *(spec.key for spec in VAT_LEGACY_SALES_FORM)})
        return filing_fields(self.historical_tax_burden, self.source_layouts,
                             carry=self.vat_filed_closing is not None, carry_sales=carry_sales,
                             stamp_scope=stamp_topics(declared),
                             stamp_settlement=frozenset(declared & STAMP_SETTLEMENT_LABELS.keys()),
                             unified_rates=unified_sales_rates(declared), aggregate_sales=self.uses_vat_sales_sum(),
                             prepayment=VAT_PREPAYMENT.key in declared, input_transfer=VAT_INPUT_TRANSFER.key in declared,
                             special_invoice_input=VAT_SPECIAL_INVOICE_INPUT.key in declared,
                             vat_output_audit=VAT_OUTPUT_AUDIT.key in declared)

    def validate_structure(self) -> None:
        if self.schema_version != SCHEMA_VERSION:
            raise ValueError("rules.json 版本不受支持。")
        if (self.periods != sorted(set(self.periods))
                or any(not re.fullmatch(PERIOD_PATTERN, p) for p in self.periods)
                or len({period[4] for period in self.periods}) != 1):
            raise ValueError("rules.json 的历史期间必须有效、唯一并按时间排序。")
        if (self.source_layouts != sorted(set(self.source_layouts))
                or not set(self.source_layouts) <= OFFICIAL_LAYOUTS):
            raise ValueError("rules.json 的历史申报表式无效。")
        layouts = set(self.source_layouts)
        if bool(SMALL_LAYOUTS & layouts) != (self.small_vat_mode is not None):
            raise ValueError("rules.json 的小规模纳税人规则口径与历史表式不符。")
        if self.small_vat_mode is not None and GENERAL_LAYOUTS & layouts:
            raise ValueError("rules.json 的小规模纳税人和一般纳税人口径冲突。")
        if self.small_vat_mode in {"review", "exempt"} and any(rule.field == VAT_PREPAYMENT.key for rule in self.rules):
            raise ValueError("rules.json 的小规模预缴规则须具有已验证的应税口径。")
        if self.vat_filed_closing is not None and (
            not layouts & GENERAL_MAIN_LAYOUTS or self.small_vat_mode is not None
            or self.vat_filed_closing < 0 or parse_amount(self.vat_filed_closing) != self.vat_filed_closing
        ):
            raise ValueError("rules.json 的已申报期末留抵元数据无效。")
        if (opening := self.vat_opening_evidence) is not None and (
            self.vat_filed_closing is None or self.ledger_source != LEDGER_SOURCE
            or not is_vat_credit_balance(opening.account, self.account_catalog.get(opening.account, ""))
            or [check.period for check in opening.backtest] != self.periods
            or len({check.expected for check in opening.backtest}) < 2
            or any(check.expected < 0 or check.expected != parse_amount(check.expected)
                   or check.calculated != check.expected for check in opening.backtest)
        ):
            raise ValueError("rules.json 的账载期初留抵回测依据无效。")
        if self.ledger_source == PROFIT_SOURCE:
            if self.account_catalog != {PROFIT_REVENUE: PROFIT_REVENUE_LABEL}:
                raise ValueError("rules.json 的利润表来源目录无效。")
        elif self.profit_snapshots or not self.account_catalog or any(
            len(code) > 48 or not re.fullmatch(ACCOUNT_PATTERN, code) or not name.strip()
            for code, name in self.account_catalog.items()
        ):
            raise ValueError("rules.json 的历史科目目录无效。")
        inactive = self.inactive_revenue_accounts
        if (inactive != sorted(set(inactive)) or any(
            code not in self.account_catalog or not code.startswith(REVENUE_PREFIXES) for code in inactive
        )):
            raise ValueError("rules.json 的历史零发生额收入科目清单无效。")
        if len(self.profit_snapshots) > MAX_HISTORY or any(
            not re.fullmatch(PERIOD_PATTERN, period) or parse_amount(value) != value
            for period, value in self.profit_snapshots.items()
        ):
            raise ValueError("rules.json 的累计利润表快照无效。")
        if self.cumulative_ledger and (
            self.ledger_source != LEDGER_SOURCE or len({period[4:5] for period in self.cumulative_ledger})
            != len(self.cumulative_ledger)
        ):
            raise ValueError("rules.json 的累计科目余额表口径无效。")
        for period, snapshot in self.cumulative_ledger.items():
            if not ledger_from_snapshot(period, snapshot).accounts.keys() <= self.account_catalog.keys():
                raise ValueError("rules.json 的累计快照含未知科目。")
        months, predecessor = open_quarter_months(self.periods[-1])
        allowed = set(months) & set(self.periods)
        if predecessor is not None and months[0] in self.open_quarter and self.open_quarter[months[0]].cumulative:
            allowed.add(predecessor)
        for period, snapshot in self.open_quarter.items():
            if period not in allowed or (period == predecessor and not snapshot.cumulative):
                raise ValueError("rules.json 的季中月账快照期间无效。")
            snapshot.restore(period, source_kind=self.ledger_source)
        if not self.historical_tax_burden or not self.historical_tax_burden.keys() <= DUE_FIELDS.keys():
            raise ValueError("rules.json 的历史税负基线无效。")
        if any(LAYOUT_TAX[layout] not in self.historical_tax_burden for layout in self.source_layouts):
            raise ValueError("rules.json 的历史申报表式超出税种范围。")
        keys = [rule.field for rule in self.rules] + self.unresolved_fields
        if STAMP in self.historical_tax_burden and not stamp_topics(keys):
            raise ValueError("rules.json 缺少印花税税目。")
        expected = {spec.key for spec in self.form()}
        if len(keys) != len(expected) or set(keys) != expected:
            raise ValueError("rules.json 的栏位缺失、重复或超出当前表单范围。")
        unmapped = self.historical_unmapped_fields
        if (unmapped != sorted(set(unmapped)) or any(
            (field in FORM_BY_KEY and (field not in STAMP_SETTLEMENT_LABELS or field in keys))
            or not re.fullmatch(r"[a-z][a-z0-9_]{0,63}", field)
            for field in unmapped
        )):
            raise ValueError("rules.json 的历史未映射栏位清单无效。")
        specs = {spec.key: spec for spec in self.form()}
        for rule in self.rules:
            if [item.period for item in rule.backtest] != self.periods:
                raise ValueError(f"{rule.field} 的历史回测期间不完整。")
            spec = specs[rule.field]
            if rule.alternatives is not None and (
                len(rule.alternatives) != min(rule.candidate_count - 1, MAX_RULE_ALTERNATIVES)
                or len(set(rule.alternatives)) != len(rule.alternatives) or rule.formula in rule.alternatives
            ):
                raise ValueError(f"{spec.label}的备选公式数量或内容与历史候选不符。")
            if spec.direct_account and (rule.candidate_count != 1 or rule.loo_max_error != 0
                    or any(check.expected != check.calculated for check in rule.backtest)):
                raise ValueError(f"{spec.label}须有唯一且精确匹配的历史来源。")
            if spec == VAT_PREPAYMENT and all(check.expected == 0 for check in rule.backtest) and not (
                {VAT_GENERAL_UNIFIED, VAT_SMALL_UNIFIED} & layouts
            ):
                raise ValueError("零抵减预缴规则须具备新版增值税主表依据。")
            if spec == VAT_INPUT_TRANSFER and (
                not any(check.expected > 0 for check in rule.backtest)
                or any(check.expected < 0 for check in rule.backtest)
            ):
                raise ValueError("进项税额转出规则须有历史正值及非负发生额证据。")
            if spec == VAT_SPECIAL_INVOICE_INPUT and (
                self.vat_filed_closing is None or not any(check.expected > 0 for check in rule.backtest)
                or any(check.expected < 0 for check in rule.backtest)
            ):
                raise ValueError("专用发票进项税额规则须有已验证的进项合计及历史非负金额证据。")
            if rule.field in STAMP_SETTLEMENT_LABELS and (
                rule.loo_max_error != 0 or any(check.expected < 0 or check.expected != check.calculated
                                               for check in rule.backtest)
                or (spec.form_sources and rule.formula != stamp_payable_formula(spec))
            ):
                raise ValueError(f"{spec.label}须逐期精确匹配历史结算金额。")
            if rule.formula == "0" and (not spec.allow_zero or not all(
                check.expected == check.calculated == 0 for check in rule.backtest
            )):
                raise ValueError(f"{spec.label}缺少零发生额规则的历史证据。")
            if spec.tax_rate != (rule.tax_rate is not None):
                raise ValueError(f"{rule.field} 的税率元数据无效。")
            if rule.tax_rate is not None:
                if not 0 < rule.tax_rate <= 1:
                    raise ValueError(f"{rule.field} 的税率必须大于 0 且不超过 1。")
                if rule.formula != rate_formula(form_ref(spec.form_sources[0]), rule.tax_rate):
                    raise ValueError(f"{spec.label}的规则无效。税率与公式不一致。")
            if spec.fixed_rate is not None and (rule.tax_rate != spec.fixed_rate or rule.loo_max_error != 0
                    or any(check.expected < 0 or check.expected != check.calculated for check in rule.backtest)):
                raise ValueError(f"{spec.label}须按适用税率精确匹配历史申报金额。")
