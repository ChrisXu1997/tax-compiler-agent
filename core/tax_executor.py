"""Apply local rules and assemble a traceable draft and review workbook in Markdown."""

from collections.abc import Mapping
from dataclasses import dataclass, field, replace
from decimal import Decimal
from hashlib import sha256
import re
from typing import Literal

from .formula import Formula, weighted_formula
from .official_forms import LEGACY_MAX_YEAR, LEGACY_SALES_UNIFIED_RATES
from .schema import (
    DUE_FIELDS, FIT_TOLERANCE, FORM_BY_KEY, LEDGER_SOURCE, MATCH_LIMIT_SUFFIX, STAMP, STAMP_GOODS, STAMP_RENT,
    STAMP_FLAG_LABELS, STAMP_SETTLEMENT_FORM, STAMP_SETTLEMENT_LABELS,
    UNIFIED_GENERAL_RATES, VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED, VAT_INPUT_TRANSFER, VAT_OUTPUT_AUDIT, VAT_SALES_LEGACY,
    VAT_SMALL_LEGACY, VAT_SMALL_THRESHOLD_LABEL, VAT_SMALL_THRESHOLD_SALES, VAT_SMALL_UNIFIED,
    PROFIT_REVENUE, PROFIT_SOURCE, VAT, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SPECIAL_INVOICE_INPUT, VAT_UNIFIED_SALES,
    Ledger, RuleSet, SmallMode, account_matches, account_ref, form_ref, is_stamp_purchase_basis, legacy_sales_has_other_scope,
    accepts_company_formula, legacy_sales_match, money, parse_amount, stamp_due_total, unified_sales_match,
)
from .risk_review import BLOCK, CHECK, HIGH, NOTICE, Finding, compare_field, uncovered
from .small_vat import SmallAmounts, forecast_small, policy_explanation
from .taxpayer import TaxpayerIdentity, same_taxpayer
from .vat_carry import (
    VAT_CARRY_KEYS, carry_amounts, current_vat_adjustment_codes, is_vat_input_total, prepayment_activity, prior_period,
    tax_refs_with_opposite_activity, vat_input_activity,
)

ACCOUNT_SCOPE_ALERTS = frozenset({"NEW_ACCOUNT", "ACCOUNT_RENAMED", "REVENUE_ACCOUNT_ACTIVATED"})
VAT_INPUT_FIELDS = {"vat_input_tax", VAT_CARRY_KEYS["input"]}
# Existing reconciliation and prefill issues can leave a numeric draft amount in place.
REVIEW_BLOCKERS = ACCOUNT_SCOPE_ALERTS | {
    "UNMAPPED_RETURN_FIELD", "UNIFIED_SALES_MISMATCH", "VAT_OUTPUT_LEDGER_DIFF", "VAT_OUTPUT_UNVERIFIED",
    "STAMP_LEDGER_DIFF", "STAMP_PURCHASE_UNMAPPED", "VAT_OPENING_LEDGER_DIFF", "VAT_OPENING_LEDGER_ONLY",
}


@dataclass(frozen=True)
class SourceValue:
    ref: str
    label: str
    amount: Decimal | None


@dataclass(frozen=True)
class CandidateValue:
    formula: str
    amount: Decimal | None


@dataclass(frozen=True)
class CheckedFormulas:
    primary: Formula
    alternatives: tuple[Formula, ...]


@dataclass(frozen=True)
class Line:
    field: str
    label: str
    tax: str
    audit: bool
    amount: Decimal | None
    formula: str | None
    tax_rate: Decimal | None
    confidence: float | None
    explanation: str
    sources: tuple[SourceValue, ...]
    status: str
    candidates: tuple[CandidateValue, ...] = ()
    candidate_issue: str | None = None
    review_finding: Finding | None = None

    @property
    def review_status(self) -> str:
        if self.amount is None or self.candidate_issue:
            return BLOCK
        if self.review_finding or self.status != '已计算' or self.weak_evidence:
            return CHECK
        return HIGH

    @property
    def weak_evidence(self) -> bool:
        return bool(self.candidates) or (self.confidence is not None and self.confidence < 0.65)

    @property
    def review_reasons(self) -> tuple[str, ...]:
        if self.review_status == CHECK and self.weak_evidence:
            reason = '存在多个候选公式，请核实取数依据。' if self.candidates else '规则置信度低于 65%，请复核来源。'
            return (reason, self.review_finding.message) if self.review_finding else (reason,)
        if self.review_finding:
            return (self.review_finding.message,)
        if self.review_status == HIGH:
            return ('规则已回测，本期计算完成，未触发跨期提示。',)
        return (self.candidate_issue or self.status,)


@dataclass(frozen=True)
class Alert:
    code: str
    message: str
    level: Literal["risk", "info"] = "risk"

    @property
    def label(self) -> str:
        return "风险预警" if self.level == "risk" else "填报说明"


@dataclass(frozen=True)
class Draft:
    period: str
    rule_digest: str
    lines: list[Line]
    revenue: Decimal
    tax_burden: dict[str, Decimal | None]
    alerts: list[Alert]
    ledger_periods: tuple[str, ...] = ()
    small_vat_mode: SmallMode | None = None
    small_vat_detail: tuple[SmallAmounts, SmallAmounts] | None = None
    ledger_source: str = LEDGER_SOURCE
    taxpayer: str | None = None
    taxpayer_identity: TaxpayerIdentity | None = field(default=None, compare=False, repr=False)

    review_findings: tuple[Finding, ...] = ()

    @property
    def review_status(self) -> str:
        if (any(line.review_status == BLOCK for line in self.lines)
                or any(alert.code in REVIEW_BLOCKERS and alert.level == 'risk' for alert in self.alerts)):
            return BLOCK
        if (self.has_risks or any(item.needs_review for item in self.review_findings)
                or any(line.review_status == CHECK for line in self.lines)):
            return CHECK
        return HIGH

    @property
    def review_reasons(self) -> tuple[str, ...]:
        reasons = [f'{line.label} · {line.status}' for line in self.lines if line.review_status == BLOCK]
        reasons.extend(alert.message for alert in self.alerts if alert.level == 'risk')
        reasons.extend(item.message for item in self.review_findings if item.needs_review)
        reasons.extend(f'{line.label} · {line.review_reasons[0]}' for line in self.lines
                       if line.review_status == CHECK and (line.weak_evidence or not line.review_finding))
        return tuple(dict.fromkeys(reasons)) or ('本期栏位已计算，未触发重点复核条件。仍需人工核对。',)

    @property
    def has_risks(self) -> bool:
        return any(alert.level == "risk" for alert in self.alerts)


def validate_formulas(ruleset: RuleSet) -> dict[str, CheckedFormulas]:
    ruleset.validate_structure()
    rules = {item.field: item for item in ruleset.rules}
    formulas: dict[str, CheckedFormulas] = {}
    for spec in ruleset.form():
        rule = rules.get(spec.key)
        if rule is None:
            continue
        if spec.form_sources:
            allowed = {form_ref(key) for key in spec.form_sources if key in formulas}
        else:
            allowed = {account_ref(code, side) for code, name in ruleset.account_catalog.items()
                       if account_matches(spec, code, name) for side in spec.sides}
            if spec.key == STAMP_GOODS.base:
                allowed.update(account_ref(code, "debit") for code, name in ruleset.account_catalog.items()
                               if is_stamp_purchase_basis(code, name))
        try:
            if rule.company_weights is not None:
                refs = {account_ref(code, side) for code in ruleset.account_catalog for side in ('debit', 'credit')}
                if (ruleset.ledger_source != LEDGER_SOURCE or not accepts_company_formula(spec)
                        or not rule.company_weights.keys() <= refs or rule.loo_max_error != 0
                        or any(c.expected != c.calculated for c in rule.backtest)
                        or len({c.expected for c in rule.backtest}) < 2
                        or weighted_formula(rule.company_weights) != rule.formula):
                    raise ValueError('企业取数公式、来源或历史验证记录不一致。')
                allowed.update(rule.company_weights)
            if spec.direct_account and rule.formula not in allowed:
                raise ValueError("此栏位须引用经验证的专用科目发生额。")
            if spec.key == VAT_CARRY_KEYS["input"] and all(check.expected == 0 for check in rule.backtest):
                direct = {account_ref(code, "debit") for code, name in ruleset.account_catalog.items()
                          if is_vat_input_total(code, name)}
                if rule.formula not in direct or rule.candidate_count != 1:
                    raise ValueError("零进项规则须引用唯一已验证的进项税额科目。")
            formula = Formula.parse(rule.formula, allowed, allow_zero=spec.allow_zero)
            if spec.form_sources and set(formula.inputs) != {form_ref(key) for key in spec.form_sources}:
                raise ValueError("公式缺少表单依赖栏位。")
            if spec.key in STAMP_SETTLEMENT_LABELS and spec.form_sources:
                _, relief, paid = spec.form_sources
                if rules[relief].formula == rules[paid].formula:
                    raise ValueError("印花税减免与已缴金额须分别有独立的科目来源。")
            alternatives = tuple(Formula.parse(value, allowed) for value in rule.alternatives or ())
            if spec.form_sources and any(set(item.inputs) != set(formula.inputs) for item in alternatives):
                raise ValueError("备选公式缺少表单依赖栏位。")
        except ValueError as exc:
            raise ValueError(f"{spec.label}的规则无效。{exc}") from exc
        formulas[spec.key] = CheckedFormulas(formula, alternatives)
    return formulas


def _check_candidates(
    formulas: CheckedFormulas, candidates_count: int, primary_amount: Decimal, values: dict[str, Decimal],
    labels: dict[str, str],
) -> tuple[tuple[CandidateValue, ...], str | None]:
    result = [CandidateValue(formulas.primary.source, primary_amount)]
    if not formulas.alternatives:
        return tuple(result), "规则文件缺少历史备选公式，请重新编译后核对本期金额。"
    amounts = [primary_amount]
    missing = set()
    for formula in formulas.alternatives:
        try:
            amount = money(formula.calculate(values))
        except ValueError:
            missing.update(set(formula.inputs) - values.keys())
            result.append(CandidateValue(formula.source, None))
        else:
            amounts.append(amount)
            result.append(CandidateValue(formula.source, amount))
    if max(amounts) - min(amounts) > FIT_TOLERANCE:
        message = f"历史候选本期金额介于 {min(amounts):,.2f} 至 {max(amounts):,.2f} 元，超过核对容差。"
    elif missing:
        message = "历史备选公式缺少本期输入：" + "、".join(labels[ref] for ref in sorted(missing)) + "。"
    elif any(candidate.amount is None for candidate in result):
        message = "历史备选公式无法计算，请核对本期账表。"
    elif len(result) < candidates_count:
        message = "历史候选数超过本地记录上限，请核对实际业务口径。"
    else:
        message = None
    return tuple(result), message


def calculate_lines(
    ledger: Ledger, ruleset: RuleSet, formulas: dict[str, CheckedFormulas], *, check_alternatives: bool = True,
) -> list[Line]:
    rules = {item.field: item for item in ruleset.rules}
    labels = {account_ref(code, side): f"{code} {name} · {label}"
              for code, name in ruleset.account_catalog.items()
              for side, label in (("debit", "借方"), ("credit", "贷方"))}
    labels.update({form_ref(key): spec.label for key, spec in FORM_BY_KEY.items()})
    labels[account_ref(PROFIT_REVENUE, "credit")] = "利润表营业收入 · 当期发生额"
    for code, months in ledger.incomplete_accounts.items():
        for side in ("debit", "credit"):
            ref = account_ref(code, side)
            if ref in labels:
                labels[ref] += f"（缺 {'、'.join(months)}）"
    values = {account_ref(account.code, side): getattr(account, side)
              for account in ledger.accounts.values() if account.code not in ledger.incomplete_accounts
              for side in ("debit", "credit")}
    renamed = {account_ref(code, side) for code, account in ledger.accounts.items()
               if code in ruleset.account_catalog and account.name != ruleset.account_catalog[code]
               for side in ('debit', 'credit')}
    purchase_reversals = {account_ref(code, "debit") for code, account in ledger.accounts.items()
                          if is_stamp_purchase_basis(code, ruleset.account_catalog.get(code, ""))
                          and (account.credit or account.debit < 0)}
    lines = []
    for spec in ruleset.form():
        rule = rules.get(spec.key)
        if rule is None:
            lines.append(Line(spec.key, spec.label, spec.tax, spec.audit, None, None,
                              None, None, "历史数据或语义证据不足。", (), "待补充规则"))
            continue
        checked = formulas[spec.key]
        formula = checked.primary
        sources = tuple(SourceValue(ref, labels[ref], values.get(ref)) for ref in formula.inputs)
        amount = None
        candidates = ()
        issue = None
        try:
            if rule.company_weights and renamed.intersection(formula.inputs):
                raise ValueError('企业取数科目已改名，请核对口径后再计算。')
            result = money(formula.calculate(values))
            amount = parse_amount(result) if rule.company_weights else result
        except ValueError as exc:
            missing = [item.label for item in sources if item.amount is None]
            status = f"无法计算，缺少输入 {'、'.join(missing)}。" if missing else str(exc)
        else:
            status = "已计算"
            if check_alternatives and spec.key in VAT_INPUT_FIELDS and all(check.expected == 0 for check in rule.backtest):
                if activity := vat_input_activity(ledger):
                    amount = None
                    status = f"本期进项税相关科目 {'、'.join(activity)} 出现发生额，历史仅验证零进项，请核对抵扣。"
            if spec.key in {STAMP_GOODS.base, STAMP_RENT.base} and amount < 0:
                amount, status = None, "合同计税依据为负，请核对合同、冲销及实际计税金额。"
            if spec.key == STAMP_GOODS.base and purchase_reversals:
                referenced = set(formula.inputs)
                for alternative in checked.alternatives if check_alternatives else ():
                    referenced.update(alternative.inputs)
                if affected := purchase_reversals & referenced:
                    names = "、".join(labels[ref] for ref in sorted(affected))
                    amount, status = None, f"采购合同计税科目有反向发生额（{names}），请核对合同及冲销。"
            if amount is not None and check_alternatives and rule.candidate_count > 1:
                candidates, issue = _check_candidates(checked, rule.candidate_count, amount, values, labels)
                if issue is not None:
                    amount, status = None, issue
            if amount is not None:
                values[form_ref(spec.key)] = amount
        lines.append(Line(spec.key, spec.label, spec.tax, spec.audit, amount, rule.formula,
                          rule.tax_rate, rule.confidence, rule.explanation, sources, status, candidates, issue))
    return lines


def _small_tax_lines(
    ledger: Ledger, ruleset: RuleSet, lines: list[Line], drift: bool,
) -> tuple[list[Line], tuple[SmallAmounts, SmallAmounts] | None]:
    mode = ruleset.small_vat_mode
    if mode is None:
        return [], None
    sales = [line for line in lines if line.field in {
        "vat_small_goods_sales", "vat_small_service_sales", "vat_small_total_sales",
    }]
    goods, services = (sales[0].amount, Decimal(0)) if len(sales) == 1 else tuple(line.amount for line in sales)
    unified = int(ledger.period[:4]) >= 2027 or VAT_SMALL_UNIFIED in ruleset.source_layouts
    amounts = None
    if goods is None or services is None:
        reason = "历史销售额映射或本期账表数据不足。"
    elif drift or money(goods + services) != money(ledger.revenue()):
        reason = "本期销售额和收入净额无法完整勾稽，或发生科目结构变化，需复核后补填税额。"
    else:
        amounts, reason = forecast_small(mode, ledger.period, (goods, services), unified=unified)
    trace = tuple(SourceValue(form_ref(line.field), line.label, line.amount) for line in sales)
    fields = (
        ("vat_small_gross", "小规模本期应纳税额", "gross"),
        ("vat_small_relief", "小规模本期应纳税额减征额", "relief"),
        ("vat_small_exempt_tax", "小规模本期免税额", "exempt_tax"),
        ("vat_due", "小规模应纳税额合计", "due"),
    )
    result = [
        Line(field, label, sales[0].tax, False, sum(getattr(item, attr) for item in amounts) if amounts else None,
             None, None, None, policy_explanation(mode), trace, reason or "条件测算，待复核")
        for field, label, attr in fields
    ]
    if unified and mode == "exempt":
        threshold_sales = money(goods + services) if amounts else None
        result.insert(-1, Line(
            VAT_SMALL_THRESHOLD_SALES, VAT_SMALL_THRESHOLD_LABEL, VAT, False, threshold_sales,
            " + ".join(source.ref for source in trace), None, None, policy_explanation(mode), trace,
            reason or "条件测算，待复核",
        ))
    return result, amounts


def _vat_carry_lines(
    ledger: Ledger, ruleset: RuleSet, lines: list[Line], drift: bool, filed_balances: Mapping[str, Decimal],
) -> tuple[list[Line], Alert]:
    amounts = {line.field: line.amount for line in lines}
    previous = prior_period(ledger.period)
    filed_opening = ruleset.vat_filed_closing if previous == ruleset.periods[-1] else filed_balances.get(previous)
    evidence = ruleset.vat_opening_evidence
    booked_opening = ledger.opening_balances.get(evidence.account) if evidence is not None else None
    opening = filed_opening if filed_opening is not None else booked_opening
    opening_conflict = filed_opening is not None and booked_opening is not None and filed_opening != booked_opening
    booked_only = filed_opening is None and booked_opening is not None
    output = amounts[VAT_CARRY_KEYS["output"]]
    gross_input = amounts[VAT_CARRY_KEYS["input"]]
    actual_input = due = closing = None
    transfer_position = next((index for index, line in enumerate(lines) if line.field == VAT_INPUT_TRANSFER.key), None)
    transfer_line = lines[transfer_position] if transfer_position is not None else None
    transfer = transfer_line.amount if transfer_line is not None else Decimal(0)
    adjustments = current_vat_adjustment_codes(ledger, transfer_ref=transfer_line.formula if transfer_line else None)
    if opening_conflict:
        status = f"科目 {evidence.account} 期初余额 {booked_opening:,.2f} 元与 {previous} 已申报留抵 {filed_opening:,.2f} 元不符。"
    elif opening is None:
        status = f"缺少紧邻上期 {previous} 的已申报期末留抵余额。"
    elif adjustments:
        status = f"本期账载增值税调整科目发生额（{'、'.join(adjustments)}），需复核后计算抵扣和应纳税额。"
    elif drift or output is None or gross_input is None or min(output, gross_input) < 0:
        status = "本期发生额缺失、冲减或科目结构变化，需复核后计算抵扣和期末留抵。"
    elif transfer is None or not 0 <= transfer <= gross_input + opening:
        status = "本期进项税额转出缺少账载依据、为负数或超过可抵扣额度，需复核。"
    elif not legacy_sales_has_other_scope(ruleset.historical_unmapped_fields) and legacy_sales_match(amounts) is False:
        status = "本期主表销项税额与销售附表合计不一致，需复核后计算抵扣和期末留抵。"
    else:
        actual_input, due, closing = carry_amounts(output, gross_input, opening, transfer)
        status = "按账载期初留抵测算，待核对已申报主表" if booked_only else "按已申报留抵结转，待复核"
    explanation = "一般计税简化口径，按可抵扣总额与销项税额的较小值计算实际抵扣额。请核对当期进项转出、退税及其他调整。"
    if transfer_position is not None:
        explanation = "按已验证的账载转出扣减本期进项与上期留抵，再计算实际抵扣、应纳税额及期末留抵。"
        if due is None:
            lines[transfer_position] = replace(transfer_line, amount=None, status=status)
    for index, line in enumerate(lines):
        if line.field == VAT_SPECIAL_INVOICE_INPUT.key and line.amount is not None:
            credit_activity = any(account.credit and account_ref(account.code, "debit") == line.formula
                                  for account in ledger.accounts.values())
            if due is None or gross_input is None or not 0 <= line.amount <= gross_input or credit_activity:
                lines[index] = replace(line, amount=None,
                                       status="专票税额超出进项合计、含反向发生额或本期进项合计待复核。")
            break
    trace = (
        SourceValue(VAT_CARRY_KEYS["output"], "本期销项税额", output),
        SourceValue(VAT_CARRY_KEYS["input"], "本期进项税额", gross_input),
        SourceValue(VAT_CARRY_KEYS["opening"], f"{previous} 已申报期末留抵", filed_opening),
    )
    if booked_opening is not None:
        code = evidence.account
        opening_period = ledger.opening_source_period or ledger.period
        trace += (SourceValue(f"a_{code.replace('.', '_')}_opening", f"{opening_period} {code} 期初借方余额", booked_opening),)
    if transfer_line is not None:
        trace += (SourceValue(form_ref(VAT_INPUT_TRANSFER.key), transfer_line.label, transfer),)
    values = (
        (VAT_CARRY_KEYS["opening"], "上期留抵税额", opening),
        ("vat_input_tax", "实际抵扣税额", actual_input),
        ("vat_due", "按一般计税方法计算的应纳税额", due),
        (VAT_CARRY_KEYS["closing"], "期末留抵税额", closing),
    )
    if opening_conflict:
        alert = Alert("VAT_OPENING_LEDGER_DIFF", status)
    elif booked_only:
        alert = Alert("VAT_OPENING_LEDGER_ONLY", f"{status}。请补核 {previous} 已申报主表，相关官方栏次留待复核。")
    else:
        alert = Alert("VAT_CARRY_REVIEW", status if due is None else explanation, "risk" if due is None else "info")
    return (
        [Line(key, label, VAT, False, amount, None, None, None, explanation, trace, status)
         for key, label, amount in values],
        alert,
    )


def _apply_vat_prepayment(
    ledger: Ledger, lines: list[Line], *, legacy_form: bool, form_changed: bool, zero_only: bool,
) -> Alert | None:
    position = next((index for index, line in enumerate(lines) if line.field == VAT_PREPAYMENT.key), None)
    if position is None:
        return None
    credit = lines[position]
    due = next(line for line in lines if line.field == "vat_due")
    payment, total = credit.amount, due.amount
    trace = (SourceValue(form_ref(due.field), "应纳税额合计", total),
             SourceValue(form_ref(credit.field), credit.label, payment))
    explanation = "应补退税额为应纳税额合计扣除本期已抵减的预缴税额，请比对税务数字账户的可抵减余额。"
    payable = None
    if form_changed:
        status = "旧版分次预缴规则尚未通过新版主表核验，请核对本期抵减及应补退税额。"
    elif zero_only and (activity := prepayment_activity(ledger)):
        status = f"本期预缴相关科目 {'、'.join(activity)} 出现发生额，历史仅验证零抵减。请核对本期抵减及应补退税额。"
    elif credit.formula in tax_refs_with_opposite_activity(ledger):
        status = "本期抵减预缴科目含反向发生额，请核对实际抵减金额。"
    elif legacy_form and any(account.code.startswith("2221") and (account.debit or account.credit)
                             and re.search(r"出口.*专用缴款书.*预缴", account.name) for account in ledger.accounts.values()):
        status = "本期存在出口专用缴款书预缴相关发生额，请核对旧版主表第 29 栏和应补退税额。"
    elif total is None or payment is None or not 0 <= payment <= total:
        status = "应纳税额或抵减数据缺失，或账载抵减超出应纳税额范围。请核对本期抵减及预缴余额。"
    else:
        payable = total - payment
        status = "按已核验的账载零抵减测算，待复核" if zero_only else "按已抵减预缴记录计算，待复核"
    if payable is None:
        lines[position] = replace(credit, amount=None, status=status)
    lines.append(Line(VAT_PAYABLE, "本期应补（退）税额", VAT, False, payable,
                      f"{form_ref(due.field)} - {form_ref(credit.field)}", None, None, explanation, trace, status))
    return Alert("VAT_PREPAYMENT_REVIEW", status if payable is None else explanation,
                 "risk" if payable is None else "info")


def _review_stamp_settlements(ledger: Ledger, lines: list[Line], drift: bool) -> list[Line]:
    amounts = {line.field: line.amount for line in lines}
    blocked = set()
    with_credit = {account_ref(account.code, "debit") for account in ledger.accounts.values() if account.credit}
    for topic, specs in STAMP_SETTLEMENT_FORM.items():
        present = [line for line in lines if line.field in {spec.key for spec in specs[:2]}]
        if not present:
            continue
        due = amounts.get(topic.due)
        available = [line.amount for line in present if line.amount is not None]
        if (drift or due is None or any(value < 0 for value in available) or sum(available) > due
                or any(line.formula in with_credit for line in present)):
            blocked.update(spec.key for spec in specs)
    if not blocked:
        return lines
    status = "印花税结算输入有反向发生额、超出应纳税额或当期结构待复核。"
    return [replace(line, amount=None, status=status) if line.field in blocked else line for line in lines]


def _review_booked_output(ledger: Ledger, lines: list[Line]) -> Alert | None:
    by_field = {line.field: line for line in lines}
    booked = by_field.get(VAT_OUTPUT_AUDIT.key)
    if booked is None:
        return None
    if booked.amount is None or booked.amount < 0 or booked.formula in tax_refs_with_opposite_activity(ledger):
        return Alert("VAT_OUTPUT_UNVERIFIED", "账载销项税额来源缺失、为负数或含反向发生额，请先核对本期账表。")
    goods, services = (by_field[key].amount for key in ("vat_goods_output", "vat_service_output"))
    if goods is not None and services is not None:
        estimated = goods + services
        if abs(booked.amount - estimated) > FIT_TOLERANCE:
            return Alert("VAT_OUTPUT_LEDGER_DIFF", f"本期账载销项税额为 {booked.amount:,.2f} 元，"
                         f"按历史规则测算为 {estimated:,.2f} 元，差额 {booked.amount - estimated:,.2f} 元。"
                         "请核对本期收入结构和发票。")
    return None


def _legacy_sales_for_new_form(
    ledger: Ledger, ruleset: RuleSet, lines: list[Line], alerts: list[Alert], revenue: Decimal,
) -> list[Line]:
    layouts = set(ruleset.source_layouts)
    if (int(ledger.period[:4]) <= LEGACY_MAX_YEAR or VAT_GENERAL_UNIFIED in layouts
            or not {VAT_GENERAL_LEGACY, VAT_SALES_LEGACY} <= layouts):
        return []
    if any(field.startswith(("vat_main_row_", "vat_sales_row_", "vat_sales_deduction_"))
           or field in {"vat_main_refund_project", "vat_main_due_adjustment"}
           for field in ruleset.historical_unmapped_fields):
        return []
    if any(alert.code in ACCOUNT_SCOPE_ALERTS | {"VAT_OUTPUT_UNVERIFIED", "VAT_OUTPUT_LEDGER_DIFF"}
           for alert in alerts) or ledger.incomplete_revenue():
        return []

    original = {line.field: line for line in lines}
    splits = {"sales": {}, "output": {}}
    for prefix, rate in LEGACY_SALES_UNIFIED_RATES.items():
        sales_line = original.get(f"{prefix}_sales")
        output_line = original.get(f"{prefix}_output")
        if (sales_line is None or output_line is None or output_line.tax_rate != UNIFIED_GENERAL_RATES[rate]
                or any(line.amount is None or line.amount < 0 for line in (sales_line, output_line))):
            return []
        splits["sales"][rate] = sales_line
        splits["output"][rate] = output_line
    booked = original.get(VAT_CARRY_KEYS["output"]) or original.get(VAT_OUTPUT_AUDIT.key)
    if booked is None or booked.amount is None or not any(
        account_matches(VAT_OUTPUT_AUDIT, item.code, item.name)
        and booked.formula == account_ref(item.code, "credit") and not item.debit
        for item in ledger.accounts.values()
    ):
        return []
    sales_sum = sum(line.amount for line in splits["sales"].values())
    output_sum = sum(line.amount for line in splits["output"].values())
    if abs(sales_sum - revenue) > FIT_TOLERANCE or abs(output_sum - booked.amount) > FIT_TOLERANCE:
        alerts.append(Alert("VAT_LEGACY_SALES_BRIDGE_REVIEW", "旧版分税率销售额或销项税额与本期账表无法勾稽，新版销售附表待复核。"))
        return []

    explanation = "旧版第 1、5 行已验证映射按相同税率转入新版全部业务栏。本期销售额与账表收入净额、销项与账载金额分别核对。"
    status = "换版测算，待复核"
    migrated = []
    for kind, detail in splits.items():
        for rate, line in detail.items():
            key = f"vat_unified_{kind}_{rate}"
            migrated.append(replace(line, field=key, label=FORM_BY_KEY[key].label,
                                    explanation=f"{explanation}{line.explanation}", status=status))

    totals = [(VAT_UNIFIED_SALES.key, sales_sum, splits["sales"])]
    if VAT_CARRY_KEYS["output"] not in original:
        totals.append(("vat_unified_output", output_sum, splits["output"]))
    for key, amount, detail in totals:
        refs = tuple(SourceValue(form_ref(line.field), line.label, line.amount) for line in detail.values())
        migrated.append(Line(key, FORM_BY_KEY[key].label, VAT, False, amount, " + ".join(ref.ref for ref in refs),
                             None, None, explanation, refs, status))
    return migrated


def execute(
    ledger: Ledger, ruleset: RuleSet, *, filed_balances: Mapping[str, Decimal] | None = None,
) -> Draft:
    taxpayer = same_taxpayer((ledger.taxpayer, ruleset.taxpayer))
    formulas = validate_formulas(ruleset)
    if ledger.cumulative or ledger.source_kind != ruleset.ledger_source:
        raise ValueError("本期财务资料与规则来源类型不一致，或累计利润表尚未换算为本期发生额。")
    if ledger.period[4] != ruleset.periods[-1][4]:
        raise ValueError("草稿和企业规则须使用相同的月度或季度口径。")
    if ledger.period <= ruleset.periods[-1]:
        raise ValueError("草稿期间须晚于规则的最后一个历史期间。")
    lines = calculate_lines(ledger, ruleset, formulas)
    alerts = []
    for field in ruleset.historical_unmapped_fields:
        spec = FORM_BY_KEY.get(field.removesuffix(MATCH_LIMIT_SUFFIX))
        if spec is not None and field.endswith(MATCH_LIMIT_SUFFIX):
            alerts.append(Alert("MATCH_SEARCH_LIMIT", f"“{spec.label}”的历史组合回测量超过上限，请人工核对候选科目。"))
            continue
        title = STAMP_SETTLEMENT_LABELS.get(field) or STAMP_FLAG_LABELS.get(field) or field
        message = {
            "vat_carry_unverified": "历史留抵余额未通过连续性或调节项目核验，请核对已申报资料。",
            "vat_prepayment_unverified": "历史申报有预缴抵减，尚无唯一且经验证的账表来源，请核对本期抵减及应补退税额。",
            "vat_input_transfer_unverified": "历史进项税额转出尚无连续、唯一的账表依据，需复核进项抵扣及留抵。",
            "vat_small_threshold_unverified": "销售附表有专用发票、扣除项目或免税分项无法勾稽，请核对免税口径。",
        }.get(field, f"历史申报栏位 {title} 尚无计算映射，请人工补录并复核申报范围。")
        alerts.append(Alert("UNMAPPED_RETURN_FIELD", message))
    if ruleset.ledger_source == PROFIT_SOURCE:
        alerts.append(Alert("PROFIT_SCOPE", "本期依据利润表营业收入，需复核账表无法反映的合同、进项税及业务结构变化。",
                            "info"))
    legacy_form_changed = int(ledger.period[:4]) >= 2027 and bool(
        {VAT_GENERAL_LEGACY, VAT_SALES_LEGACY} & set(ruleset.source_layouts)
    )
    if legacy_form_changed:
        alerts.append(Alert("VAT_FORM_VERSION", "本期须按新版增值税主表复核。请核对首期结转、当期调整及应补退税额。"))
    if VAT_GENERAL_UNIFIED in ruleset.source_layouts:
        alerts.append(Alert("VAT_UNIFIED_REVIEW", "新版增值税草稿使用已验证的账表映射，请复核进项明细、留抵和预缴。",
                            "info"))
        if ruleset.vat_filed_closing is None and any(
            line.field == "vat_due" and line.amount is not None and line.amount < 0 for line in lines
        ):
            status = "本期映射得到负应纳税额，缺少可验证的留抵口径，请核对上期留抵、进项抵扣及本期调整。"
            lines = [replace(line, amount=None, status=status) if line.field in {"vat_input_tax", "vat_due"} else line
                     for line in lines]
            alerts.append(Alert("VAT_CARRY_REVIEW", status))
    if int(ledger.period[:4]) >= 2027 and VAT_SMALL_LEGACY in ruleset.source_layouts:
        alerts.append(Alert("VAT_SMALL_FORM_VERSION", "小规模纳税人本期应使用新版表式，请按新版核对测算金额。"))
    for code in sorted(ledger.accounts.keys() - ruleset.account_catalog.keys()):
        account = ledger.accounts[code]
        alerts.append(Alert("NEW_ACCOUNT", f"新增科目结构漂移：{code} {account.name}。"
                            f"本期借方 {account.debit:,.2f}、贷方 {account.credit:,.2f} 元，"
                            "历史规则尚未覆盖该科目，请复核合同、税目及申报影响。"))
    for code in sorted(ledger.accounts.keys() & ruleset.account_catalog.keys()):
        if ledger.accounts[code].name != ruleset.account_catalog[code]:
            alerts.append(Alert("ACCOUNT_RENAMED", f"科目 {code} 的名称与历史目录不同，请核对科目口径。"))
    for code in ruleset.inactive_revenue_accounts:
        account = ledger.accounts.get(code)
        if account is not None and (account.debit or account.credit):
            alerts.append(Alert("REVENUE_ACCOUNT_ACTIVATED", f"收入科目 {code} {account.name} 在训练各期均无发生额，"
                                f"本期借方 {account.debit:,.2f}、贷方 {account.credit:,.2f} 元。请核对业务及申报影响。"))
    used_refs = {source.ref for line in lines for source in line.sources}
    unavailable = (ruleset.account_catalog.keys() - ledger.accounts.keys()) | ledger.incomplete_accounts.keys()
    for code in sorted(unavailable & ruleset.account_catalog.keys()):
        if not any(account_ref(code, side) in used_refs for side in ("debit", "credit")):
            continue
        months = ledger.incomplete_accounts.get(code)
        reason = f"缺少 {'、'.join(months)} 月账资料" if months else "未出现在本期账表"
        alerts.append(Alert("RULE_ACCOUNT_MISSING", f"规则引用的科目 {code} {ruleset.account_catalog[code]}：{reason}。"
                            "请核实科目停用或导出范围，并在确无发生额时提供明确的零值。"))
    if checked := formulas.get(STAMP_GOODS.base):
        purchase_inputs = {ref for formula in (checked.primary, *checked.alternatives) for ref in formula.inputs}
        pending_purchases = sorted(account.code for account in ledger.accounts.values()
                                   if (account.debit or account.credit)
                                   and is_stamp_purchase_basis(account.code, account.name)
                                   and account_ref(account.code, "debit") not in purchase_inputs)
        if pending_purchases:
            alerts.append(Alert("STAMP_PURCHASE_UNMAPPED", f"采购合同计税科目 {'、'.join(pending_purchases)} 本期有发生额，"
                                "现有买卖合同规则未覆盖。请核对合同和本期计税金额。"))
    drift = any(alert.code in ACCOUNT_SCOPE_ALERTS for alert in alerts)
    if any(line.field in STAMP_SETTLEMENT_LABELS for line in lines):
        lines = _review_stamp_settlements(ledger, lines, drift)
    revenue = ledger.revenue()
    incomplete_revenue = ledger.incomplete_revenue()
    main_amounts = {line.field: line.amount for line in lines}
    total = main_amounts.get(VAT_UNIFIED_SALES.key)
    revenue_mismatch = (ruleset.uses_vat_sales_sum()
                        and (total is None or bool(incomplete_revenue) or abs(total - revenue) > FIT_TOLERANCE))
    sales_mismatch = revenue_mismatch or unified_sales_match(main_amounts) is False
    if sales_mismatch:
        status = ("分税率销售额无法与本期账表收入净额勾稽，请核对账表范围和新增业务。" if revenue_mismatch
                  else "新版增值税主表销售额或销项税额与销售附表合计不一致，请核对当期业务。")
        alerts.append(Alert("UNIFIED_SALES_MISMATCH", status))
        blocked = {"vat_due", VAT_UNIFIED_SALES.key} if revenue_mismatch else {"vat_due"}
        lines = [replace(line, amount=None, status=status) if line.field in blocked else line for line in lines]
    derived, small_detail = _small_tax_lines(ledger, ruleset, lines, drift or bool(incomplete_revenue))
    if derived:
        due = derived[-1]
        alerts.append(Alert("VAT_SMALL_REVIEW", due.status if due.amount is None else due.explanation,
                            "risk" if due.amount is None else "info"))
    if ruleset.vat_filed_closing is not None:
        derived, warning = _vat_carry_lines(ledger, ruleset, lines, drift or sales_mismatch, filed_balances or {})
        alerts.append(warning)
    for line in lines:
        if line.candidate_issue:
            alerts.append(Alert("RULE_CANDIDATE_REVIEW", f"{line.label}待人工复核。{line.candidate_issue}"))
        elif line.amount is None:
            alerts.append(Alert("UNRESOLVED_LINE", f"{line.label}待人工补核。{line.status}"))
    lines.extend(derived)
    prepayment_form_changed = legacy_form_changed and VAT_GENERAL_UNIFIED not in ruleset.source_layouts
    prepayment_rule = next((rule for rule in ruleset.rules if rule.field == VAT_PREPAYMENT.key), None)
    zero_prepayment = prepayment_rule is not None and all(check.expected == 0 for check in prepayment_rule.backtest)
    if notice := _apply_vat_prepayment(ledger, lines, legacy_form=VAT_GENERAL_LEGACY in ruleset.source_layouts,
                                       form_changed=prepayment_form_changed, zero_only=zero_prepayment):
        alerts.append(notice)
    amounts = {line.field: line.amount for line in lines}
    if notice := _review_booked_output(ledger, lines):
        alerts.append(notice)
    if (booked := amounts.get("stamp_booked")) is not None and (due := amounts.get("stamp_goods_due")) is not None:
        if booked != due:
            alerts.append(Alert("STAMP_LEDGER_DIFF", f"印花税账载线索为 {booked:,.2f} 元，"
                                f"买卖合同草稿为 {due:,.2f} 元，差额 {booked - due:,.2f} 元。"
                                "请核对凭证和缴款期间。"))
    ratios = {}
    if incomplete_revenue:
        alerts.append(Alert("BURDEN_UNAVAILABLE", f"收入科目的月度资料不完整，税负率待核对。{incomplete_revenue}。"))
    elif revenue <= 0:
        alerts.append(Alert("BURDEN_UNAVAILABLE", "本期收入净额小于或等于零，税负率无法比较。"))
    for tax, baseline in ruleset.historical_tax_burden.items():
        due = stamp_due_total(amounts) if tax == STAMP else amounts[DUE_FIELDS[tax]]
        ratio = due / revenue if due is not None and revenue > 0 and not incomplete_revenue else None
        ratios[tax] = ratio
        if baseline is None:
            alerts.append(Alert("BURDEN_BASELINE_UNAVAILABLE", f"{tax}历史期间没有正的收入净额，无法比较税负率。",
                                "info"))
            continue
        if ratio is None:
            continue
        delta = abs(ratio - baseline)
        if delta > abs(baseline) * ruleset.burden_threshold:
            deviation = f"相对偏离 {delta / abs(baseline):.2%}" if baseline else "历史基线为零"
            alerts.append(Alert("BURDEN_DRIFT", f"{tax}税负率 {ratio:.4%}，历史均值 {baseline:.4%}，"
                                f"{deviation}，超过 ±{ruleset.burden_threshold:.0%} 的复核阈值。"))
    lines.extend(_legacy_sales_for_new_form(ledger, ruleset, lines, alerts, revenue))
    excluded = {"taxpayer"} if ruleset.taxpayer is None else set()
    if not ruleset.open_quarter:
        excluded.add("open_quarter")
    if not ruleset.inactive_revenue_accounts:
        excluded.add("inactive_revenue_accounts")
    digest = sha256(ruleset.model_dump_json(exclude=excluded).encode("utf-8")).hexdigest()
    identity = ledger.taxpayer_identity
    if identity is not None and identity.fingerprint != ruleset.taxpayer:
        identity = None
    rules = {rule.field: rule for rule in ruleset.rules}
    findings = []
    for index, line in enumerate(lines):
        rule = rules.get(line.field)
        if rule and rule.backtest and line.amount is not None:
            if finding := compare_field(rule, line.label, line.amount):
                findings.append(finding)
                lines[index] = replace(line, review_finding=finding)
    findings.extend(uncovered(ledger, used_refs))
    return Draft(ledger.period, digest, lines, revenue, ratios, alerts,
                 ledger.source_periods or (ledger.period,), ruleset.small_vat_mode, small_detail, ledger.source_kind,
                 taxpayer, taxpayer_identity=identity, review_findings=tuple(findings))


def _md(value: object) -> str:
    one_line = " ".join(str(value).splitlines())
    return re.sub(r"([\\&<>\x60*_\[\]|!])", r"\\\1", one_line)


def _display(value: Decimal | None) -> str:
    return "待补核" if value is None else f"{value:,.2f}"


def render_workpaper(draft: Draft, ruleset: RuleSet) -> str:
    sections = [
        f"# 人工复核与红线预警底稿 · {draft.period}",
        f"- 状态：{'存在风险，待人工复核' if draft.has_risks else '草稿，待人工复核'}",
        f"- 历史期间：{'、'.join(ruleset.periods)}",
        f"- 本期账表来源期间：{'、'.join(draft.ledger_periods)}",
        f"- 财务资料：{'利润表' if draft.ledger_source == PROFIT_SOURCE else '科目余额表'}",
        f"- 编译方式：{_md(ruleset.compiler)}",
        f"- 规则 SHA-256：{draft.rule_digest}",
        f"- 本期收入净额：{draft.revenue:,.2f} 元",
        f"- 底稿分级：{draft.review_status}",
        f"- {NOTICE}",
        "", "## 分级原因", "",
        *(f"- {_md(reason)}" for reason in draft.review_reasons),
        "", "## 未覆盖科目反查（一般提示）", "",
        *(f"- {_md(item.message)}" for item in draft.review_findings if not item.needs_review),
        "", "## 红线预警", "",
    ]
    sections.extend((f"- **🔴 {_md(alert.code)}** · {_md(alert.message)}" for alert in draft.alerts if alert.level == "risk")
                    if draft.has_risks else ("- 当前未触发已配置的风险预警。",))
    if any(alert.level == "info" for alert in draft.alerts):
        sections.extend(("", "## 填报说明", ""))
        sections.extend(f"- **{_md(alert.code)}** · {_md(alert.message)}" for alert in draft.alerts if alert.level == "info")
    sections.extend(("", "## 税负率比较", "",
                     "| 税种 | 本期 | 历史均值 | 相对阈值 |", "| --- | ---: | ---: | ---: |"))
    for tax, ratio in draft.tax_burden.items():
        current = "待补核" if ratio is None else f"{ratio:.4%}"
        baseline = ruleset.historical_tax_burden[tax]
        historical = "无可用基线" if baseline is None else f"{baseline:.4%}"
        sections.append(f"| {tax} | {current} | {historical} | ±{ruleset.burden_threshold:.0%} |")
    sections.extend(("", "## 申报草稿（元）", "", "| 税种 | 栏位 | 金额 | 状态 |", "| --- | --- | ---: | --- |"))
    sections.extend(f"| {line.tax} | {line.label} | {_display(line.amount)} | {_md(line.status)} |"
                    for line in draft.lines if not line.audit)
    sections.extend(("", "## 计算溯源与账载复核", ""))
    for line in draft.lines:
        sections.extend((f"### {line.label}", "", f"- 金额：{_display(line.amount)}",
                         f"- 公式：{_md(line.formula or ('按已验证口径执行' if line.sources else '待补充规则'))}",
                         f"- 底稿分级：{line.review_status} · {_md('、'.join(line.review_reasons))}",
                         f"- 审计解释：{_md(line.explanation)}"))
        if line.tax_rate is not None:
            sections.append(f"- 历史拟合税率：{line.tax_rate.normalize():f}")
        if line.confidence is not None:
            sections.append(f"- 审计置信度：{line.confidence:.0%}")
        sections.extend(f"- 输入：{_md(item.ref)} · {_md(item.label)} · {_display(item.amount)}"
                        for item in line.sources)
        sections.extend(f"- 候选复算：{_md(candidate.formula)} · {_display(candidate.amount)}"
                        for candidate in line.candidates)
        sections.append("")
    rules = {rule.field: rule for rule in ruleset.rules}
    sections.extend(("## 历史回测（元）", "", "| 栏位 | 期间 | 历史金额 | 规则回放 | 候选留一最大误差 |",
                     "| --- | --- | ---: | ---: | ---: |"))
    for line in draft.lines:
        if (rule := rules.get(line.field)) is not None:
            sections.extend(f"| {line.label} | {check.period} | {check.expected:,.2f} "
                            f"| {check.calculated:,.2f} | {rule.loo_max_error:,.2f} |" for check in rule.backtest)
    return "\n".join(sections) + "\n"
