"""Compile validated numeric candidates with optional LLM semantic selection."""

from collections.abc import Callable
from dataclasses import replace
from decimal import Decimal
import json
import os
from pathlib import Path

from dotenv import load_dotenv
from openai import APIConnectionError, APIStatusError, OpenAI, OpenAIError
from pydantic import Field, ValidationError

from .data_io import MAX_FILE_BYTES, atomic_write, read_path
from .formula import rate_formula
from .math_matcher import (
    MAX_PRESENTED_CANDIDATES, Candidate, CandidateSearchLimit, find_candidates, pair_history,
)
from .prompts import RESPONSE_FORMAT, SYSTEM_PROMPT
from .review_notes import ReviewNotes
from .schema import (
    BURDEN_THRESHOLD, DUE_FIELDS, FIT_TOLERANCE, FORM_BY_KEY, SCHEMA_VERSION,
    GENERAL_LAYOUTS, GENERAL_MAIN_LAYOUTS, MATCH_LIMIT_SUFFIX, MAX_RULE_ALTERNATIVES, REVENUE_PREFIXES, SMALL_LAYOUTS,
    STAMP, STAMP_GOODS, STAMP_RENT,
    STAMP_MAIN, STAMP_SETTLEMENT_FORM, STAMP_SETTLEMENT_LABELS,
    VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED, VAT_INPUT_TRANSFER, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SALES_LEGACY,
    VAT_OUTPUT_AUDIT, VAT_SMALL_UNIFIED, VAT_SPECIAL_INVOICE_INPUT, VAT_UNIFIED_SALES,
    FieldSpec, HistoricalCheck, Ledger, LedgerSnapshot, Return, Rule, RuleModel, RuleSet, account_matches, account_ref,
    accepts_company_formula, filing_fields,
    form_ref, target_key,
    money, stamp_due_total, stamp_payable_formula, stamp_topics, unified_sales_components, unified_sales_rates,
    unified_sales_sum_formula,
)
from .small_vat import HISTORICAL_ONLY, UNIFIED_SMALL_HISTORY, small_history_mode
from .tax_executor import calculate_lines, validate_formulas
from .taxpayer import same_taxpayer
from .vat_carry import (
    VAT_CARRY_KEYS, VERIFIED_ADJUSTMENTS, current_vat_adjustment_codes, find_opening_evidence,
    is_vat_input_total, prepayment_activity, tax_refs_with_opposite_activity, vat_input_activity, verified_closing,
)

PROJECT_DIR = Path(__file__).resolve().parents[1]
MODEL_TIMEOUT = 45.0
OFFLINE_CONFIDENCE = 0.65
AMBIGUOUS_CONFIDENCE = 0.70
VAT_ACTIVITY_KEYS = {VAT_CARRY_KEYS["output"], VAT_CARRY_KEYS["input"]}


class Decision(RuleModel):
    field: str
    candidate_id: str | None
    confidence: float = Field(ge=0, le=1)
    explanation: str = Field(min_length=1, max_length=600)


class Decisions(RuleModel):
    decisions: list[Decision] = Field(max_length=len(FORM_BY_KEY))


def model_configured() -> bool:
    load_dotenv(PROJECT_DIR / ".env", override=False)
    return bool(os.getenv("MODEL_NAME") and os.getenv("OPENAI_API_KEY"))


def _request_decisions(payload: list[dict], client: OpenAI, model: str) -> dict[str, Decision]:
    try:
        response = client.chat.completions.create(
            model=model,
            temperature=0.0,
            response_format=RESPONSE_FORMAT,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
            ],
        )
    except APIStatusError as exc:
        raise ValueError(f"模型接口返回 HTTP {exc.status_code}。"
                         "请检查接入配置、模型及严格 JSON Schema 支持。") from exc
    except APIConnectionError as exc:
        raise ValueError("无法连接模型接口或请求超时，请检查服务地址和网络。") from exc
    except OpenAIError as exc:
        raise ValueError("模型请求失败，请核对 SDK 与模型接口配置。") from exc
    if not response.choices:
        raise ValueError("模型没有返回可用的结构化判断。")
    choice = response.choices[0]
    if choice.finish_reason != "stop" or choice.message.refusal or not choice.message.content:
        raise ValueError("模型响应被拒绝、截断或为空。")
    try:
        parsed = Decisions.model_validate_json(choice.message.content, strict=True)
    except ValidationError as exc:
        raise ValueError("模型响应未通过结构化判断校验。") from exc
    result = {item.field: item for item in parsed.decisions}
    if len(result) != len(parsed.decisions) or result.keys() != {item["field"] for item in payload}:
        raise ValueError("模型响应缺少栏位、包含未知栏位或重复判断。")
    return result


def _review_batches(payload: list[dict]):
    """Never split an individual field or mix taxes in one model request."""
    batch = []
    size = 2
    for entry in payload:
        length = len(json.dumps(entry, ensure_ascii=False).encode('utf-8'))
        if length + 2 > 24000:
            raise ValueError('单栏模型输入过长，请缩短科目名称、移除笔记或使用离线模式。')
        if batch and (batch[0]['tax'] != entry['tax'] or len(batch) >= 8 or size + length + 2 > 24000):
            yield batch
            batch, size = [], 2
        size += length + (2 if batch else 0)
        batch.append(entry)
    if batch:
        yield batch


def _review_all(payload: list[dict], client: OpenAI, model: str) -> dict[str, Decision]:
    batches = list(_review_batches(payload))
    decisions = {}
    for batch in batches:
        decisions.update(_request_decisions(batch, client, model))
    return decisions


def _llm_decisions(payload: list[dict], client: OpenAI | None, model: str | None) -> tuple[dict, str]:
    load_dotenv(PROJECT_DIR / ".env", override=False)
    model = model or os.getenv("MODEL_NAME")
    if not model:
        raise ValueError("请通过环境变量或项目 .env 设置 MODEL_NAME。")
    if client is not None:
        return _review_all(payload, client, model), f"llm:{model}"
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("请设置 OPENAI_API_KEY。无密钥时可显式选择离线编译。")
    try:
        with OpenAI(api_key=api_key, base_url=os.getenv("OPENAI_BASE_URL") or None,
                    timeout=MODEL_TIMEOUT, max_retries=1) as configured:
            return _review_all(payload, configured, model), f"llm:{model}"
    except OpenAIError as exc:
        raise ValueError("无法初始化模型客户端，请检查接入配置。") from exc


def _candidate_payload(
    field: str, candidates: dict[str, Candidate], labels: dict[str, str], count: int, source: str,
) -> dict:
    spec = FORM_BY_KEY[field]
    checks = next(iter(candidates.values())).checks
    return {
        "field": field, "label": spec.label, "tax_rate_field": spec.tax_rate, "tax": spec.tax,
        "history": {"periods": [check.period for check in checks], "source": source,
                    "distinct_values": len({check.expected for check in checks}),
                    "zero_periods": sum(check.expected == 0 for check in checks)},
        "is_ledger_cross_check": spec.audit, "candidate_count": count,
        "candidates": [
            {"id": key, "formula": candidate.formula,
             "sources": {ref: labels[ref] for ref in candidate.sources},
             "errors_cents": [int((c.calculated - c.expected) * 100) for c in candidate.checks],
             "max_loo_error": str(candidate.loo_error)}
            for key, candidate in candidates.items()
        ],
    }


def _offline_preference(spec: FieldSpec, matches: list[Candidate], notes: ReviewNotes,
                        previous: tuple[str, str] | None) -> tuple[Candidate | None, str | None]:
    """Choose only among already validated candidates, before model display limits."""
    if previous:
        return next((c for c in matches if c.formula == previous[1]), None), None
    if len(matches) > 1 and not spec.form_sources and (habit := notes.account_habit(spec)):
        ref, code = habit
        direct = {account_ref(code, side) for side in spec.sides}
        choices = [c for c in matches if c.formula in direct and c.sources == (c.formula,)]
        if len(choices) == 1:
            return choices[0], ref
    return None, None


def _offline_decisions(payload: list[dict]) -> dict[str, Decision]:
    decisions = {}
    for entry in payload:
        prior_id = entry.get('previous', {}).get('candidate_id')
        candidate = next((c for c in entry['candidates'] if c['id'] == prior_id), entry['candidates'][0])
        sources = "、".join(candidate["sources"].values())
        evidence = f"历史期间内，{sources}的候选关系通过逐期留一验证。"
        if not sources:
            evidence = "历史各期正式申报表的本栏金额均为零。请核对本期是否新增相应业务。"
        elif entry["is_ledger_cross_check"]:
            evidence += "账载金额与历史申报税额一致，可能涉及混记和重分类，需查原始凭证。"
        elif entry["field"] == "stamp_goods_base":
            evidence += "涉及销售或采购合同的金额须核对合同计税依据和明细账。"
        elif entry["field"] in {"vat_goods_sales", "vat_service_sales"}:
            evidence += "历史比例可作为收入拆分假设，需核对合同和明细账。"
        else:
            evidence += "需核对相关申报口径、适用条件和原始业务资料。"
        if entry["candidate_count"] > 1:
            selection = '与旧公式一致的候选' if prior_id else '排序第一项'
            if ref := entry.get('habit_ref'):
                selection = f'本地会计习惯（{ref}）指定科目的唯一直接取数候选，仍需人工复核'
            evidence += f'存在多个通过数值检验的候选，当前采用{selection}。'
        decisions[entry["field"]] = Decision(
            field=entry["field"], candidate_id=candidate["id"], confidence=OFFLINE_CONFIDENCE,
            explanation=evidence,
        )
    return decisions


def _baselines(history: list[tuple[Ledger, Return]], taxes: frozenset[str]) -> dict[str, Decimal | None]:
    for ledger, _ in history:
        if incomplete := ledger.incomplete_revenue():
            raise ValueError(f"{ledger.period} 的历史收入科目月度资料不完整，无法建立税负基线。{incomplete}。")
    revenues = [ledger.revenue() for ledger, _ in history]
    result = {}
    for tax, key in DUE_FIELDS.items():
        if tax not in taxes:
            continue
        dues = [stamp_due_total(declaration.amounts) if tax == STAMP else declaration.amounts.get(key)
                for _, declaration in history]
        if any(due is None for due in dues):
            raise ValueError(f"历史申报表缺少 {tax}应纳税栏位 {key}，无法建立税负基线。")
        ratios = [due / revenue for due, revenue in zip(dues, revenues) if due is not None and revenue > 0]
        result[tax] = sum(ratios) / len(ratios) if ratios else None
    return result


def _comparable_history(
    history: list[tuple[Ledger, Return]], layouts: set[str],
) -> list[tuple[Ledger, Return]]:
    if VAT_SMALL_UNIFIED not in layouts and VAT_GENERAL_UNIFIED not in layouts:
        return history
    result = []
    for ledger, item in history:
        source = item.amounts
        computed = {}
        if VAT_SMALL_UNIFIED in layouts and VAT_SMALL_UNIFIED not in item.source_layouts:
            required = {"vat_small_goods_sales", "vat_small_service_sales"}
            if required <= source.keys():
                computed["vat_small_total_sales"] = sum((source[key] for key in required), Decimal(0))
        if VAT_GENERAL_UNIFIED in layouts and VAT_GENERAL_UNIFIED not in item.source_layouts:
            if not any(key.startswith("vat_sales_row_") or key in {"vat_main_row_5", "vat_main_row_7", "vat_main_row_8"}
                       for key in source):
                keys = {"vat_goods_sales", "vat_service_sales"}
                if keys <= source.keys():
                    computed["vat_unified_sales"] = sum((source[key] for key in keys), Decimal(0))
            outputs = {"vat_goods_output", "vat_service_output"}
            if outputs <= source.keys() and not any(
                key.startswith(("vat_sales_row_", "vat_sales_deduction_")) for key in source
            ):
                computed["vat_unified_output"] = sum((source[key] for key in outputs), Decimal(0))
        result.append((ledger, replace(item, amounts=computed | source)))
    return result


def _inactive_revenue_accounts(history: list[tuple[Ledger, Return]]) -> list[str]:
    inactive = None
    for ledger, _ in history:
        zero = {code for code, account in ledger.accounts.items() if code.startswith(REVENUE_PREFIXES)
                and code not in ledger.incomplete_accounts and not (account.debit or account.credit)}
        inactive = zero if inactive is None else inactive & zero
        if not inactive:
            return []
    return sorted(inactive or ())


def _verified_prepayment_history(filed: list[Return], layout: str) -> bool:
    for form in filed:
        values = form.amounts
        prepaid, payable = values.get(VAT_PREPAYMENT.key), values.get(VAT_PAYABLE)
        if (layout not in form.source_layouts or prepaid is None or payable is None
                or not 0 <= prepaid <= values["vat_due"] or payable != values["vat_due"] - prepaid
                or any(key.startswith("vat_unified_0b") and key not in VERIFIED_ADJUSTMENTS for key in values)
                or (layout == VAT_SMALL_UNIFIED and values.get("vat_unified_refund_project"))):
            return False
    return True


def _verified_zero_account(
    history: list[tuple[Ledger, Return]], *, matches_account: Callable[[str, str], bool],
    activity: Callable[[Ledger], tuple[str, ...]], side: str,
) -> tuple[list[Candidate], dict[str, str]]:
    if any(activity(ledger) for ledger, _ in history):
        return [], {}
    matches = [source for source in history[0][0].accounts.values()
               if not (source.debit or source.credit) and matches_account(source.code, source.name) and all(
                   ledger.accounts.get(source.code) == source and source.code not in ledger.incomplete_accounts
                   for ledger, _ in history
               )]
    if len(matches) != 1:
        return [], {}
    source, = matches
    ref = account_ref(source.code, side)
    zero = Decimal(0)
    checks = tuple(HistoricalCheck(period=ledger.period, expected=zero, calculated=zero) for ledger, _ in history)
    return [Candidate(ref, (ref,), Decimal(1), checks, zero)], {ref: f"{source.code} {source.name} · 借贷均为零"}


def _unique_direct_match(matches: list[Candidate]) -> list[Candidate]:
    exact = [match for match in matches if match.loo_error == 0
             and all(check.expected == check.calculated for check in match.checks)]
    return exact if len(exact) == 1 else []


def _output_audit(history: list[tuple[Ledger, Return]]) -> tuple[Rule | None, list[tuple[Ledger, Return]]]:
    keys = ("vat_goods_output", "vat_service_output")
    if any(not set(keys) <= declaration.amounts.keys() for _, declaration in history):
        return None, history
    targets = [sum(declaration.amounts[key] for key in keys) for _, declaration in history]
    if any(value < 0 for value in targets):
        return None, history
    audited = [(ledger, replace(declaration, amounts=declaration.amounts | {VAT_OUTPUT_AUDIT.key: total}))
               for (ledger, declaration), total in zip(history, targets)]
    matches, labels = find_candidates(VAT_OUTPUT_AUDIT, audited)
    reversed_refs = set().union(*(tax_refs_with_opposite_activity(ledger) for ledger, _ in audited))
    exact = _unique_direct_match([match for match in matches if match.formula not in reversed_refs])
    if not exact:
        return None, history
    candidate, = exact
    return Rule(field=VAT_OUTPUT_AUDIT.key, formula=candidate.formula, tax_rate=None,
                confidence=OFFLINE_CONFIDENCE, candidate_count=1, loo_max_error=Decimal(0),
                explanation=f"{labels[candidate.formula]}逐期精确匹配历史货物和服务销项税额合计。此数据用于独立复核。",
                backtest=list(candidate.checks), alternatives=[]), audited


def _stamp_settlement_fields(filed: list[Return]) -> frozenset[str]:
    fields = set()
    for topic, specs in STAMP_SETTLEMENT_FORM.items():
        relief, paid, payable = (spec.key for spec in specs)
        keys = {topic.due, relief, paid, payable}
        if all(STAMP_MAIN in item.source_layouts and keys <= item.amounts.keys()
               and not item.amounts.get("stamp_main_settlement_partial")
               and min(item.amounts[key] for key in keys) >= 0
               and item.amounts[topic.due] - item.amounts[relief] - item.amounts[paid] == item.amounts[payable]
               for item in filed) and all(any(item.amounts[key] > 0 for item in filed) for key in (relief, paid)):
            fields.update((relief, paid, payable))
    return frozenset(fields)


def _verified_sales_sum(history: list[tuple[Ledger, Return]], rules: dict[str, Rule],
                        rates: frozenset[str]) -> Rule | None:
    field = VAT_UNIFIED_SALES.key
    components = unified_sales_components(rates)
    if len(components) < 2 or not set(components) <= rules.keys():
        return None
    sources = [rules[key] for key in components]
    loo_bound = sum(rule.loo_max_error for rule in sources)
    if loo_bound > FIT_TOLERANCE:
        return None
    checks = []
    for index, (ledger, declaration) in enumerate(history):
        total = declaration.amounts.get(field)
        calculated = sum(rule.backtest[index].calculated for rule in sources)
        if (total is None or total != ledger.revenue() or not set(components) <= declaration.amounts.keys()
                or total != sum(declaration.amounts[key] for key in components)
                or abs(total - calculated) > FIT_TOLERANCE):
            return None
        checks.append(HistoricalCheck(period=ledger.period, expected=total, calculated=calculated))
    return Rule(
        field=field, formula=unified_sales_sum_formula(components), tax_rate=None,
        confidence=min(rule.confidence for rule in sources),
        explanation="历史各期分税率销售额合计与申报主表和账表收入净额一致，本期求和后再次核对收入净额。",
        candidate_count=1, loo_max_error=loo_bound, backtest=checks, alternatives=[],
    )


def compile_rules(
    ledgers: list[Ledger], returns: list[Return], *, offline: bool = False,
    client: OpenAI | None = None, model: str | None = None,
    reviewer: Callable[[list[dict]], dict[str, Decision]] | None = None,
    taxes: frozenset[str] = frozenset(DUE_FIELDS),
    snapshots: dict[str, Decimal] | None = None,
    cumulative: dict[str, LedgerSnapshot] | None = None,
    previous: tuple[RuleSet, ...] = (), notes: ReviewNotes = ReviewNotes(), share_notes: bool = False,
    discovery=None,
) -> RuleSet:
    if share_notes and (offline or not notes.lines):
        raise ValueError('向模型提供笔记片段须使用模型语义编译，并提供可学习的历史笔记。')
    taxpayer = same_taxpayer(item.taxpayer for item in (*ledgers, *returns))
    same_taxpayer([taxpayer, *(prior.taxpayer for prior in previous)])
    history = pair_history(ledgers, returns)
    if len({ledger.source_kind for ledger, _ in history}) != 1 or any(ledger.cumulative for ledger, _ in history):
        raise ValueError("训练须使用同一种财务资料，并先将累计额转换为各期发生额。")
    if not taxes or not taxes <= DUE_FIELDS.keys():
        raise ValueError("编译税种超出支持范围。")
    baselines = _baselines(history, taxes)
    layouts = {layout for _, declaration in history for layout in declaration.source_layouts}
    small_mode = None
    if SMALL_LAYOUTS & layouts:
        if GENERAL_LAYOUTS & layouts or any(
            not SMALL_LAYOUTS & item.source_layouts for _, item in history
        ):
            raise ValueError("小规模增值税编译要求历史各期使用同一纳税人类型且提供正式小规模主表。")
        small_mode = small_history_mode([item for _, item in history])
    closing = None
    filed = [item for _, item in history]
    reported_transfer = any(item.amounts.get(VAT_INPUT_TRANSFER.key) for item in filed)
    has_carry = bool(GENERAL_MAIN_LAYOUTS & layouts and (reported_transfer or any(
        item.amounts.get(VAT_CARRY_KEYS["closing"]) for item in filed
    )))
    use_main_sales_basis = VAT_GENERAL_UNIFIED in layouts or (
        VAT_GENERAL_LEGACY in layouts and VAT_SALES_LEGACY not in layouts
    )
    legacy_prepayment = VAT_GENERAL_LEGACY in layouts and any(
        item.amounts.get(VAT_PREPAYMENT.key) for item in filed
    ) and _verified_prepayment_history(filed, VAT_GENERAL_LEGACY)
    input_transfer = False
    if (has_carry or use_main_sales_basis or legacy_prepayment) and all(
        item.source_layouts & GENERAL_MAIN_LAYOUTS for item in filed
    ):
        closing = verified_closing(filed, input_transfer=reported_transfer)
        if reported_transfer and closing is not None:
            transfer_matches, transfer_labels = find_candidates(VAT_INPUT_TRANSFER, history)
            transfer_matches = _unique_direct_match(transfer_matches)
            input_transfer = bool(transfer_matches) and not any(
                current_vat_adjustment_codes(ledger, transfer_ref=transfer_matches[0].formula)
                for ledger, _ in history
            )
            if not input_transfer:
                closing = None
    rate_sets = {unified_sales_rates(entry.amounts) for entry in filed}
    unified_rates = rate_sets.pop() if len(rate_sets) == 1 else frozenset()
    prepayment = (
        closing is not None and (legacy_prepayment or _verified_prepayment_history(filed, VAT_GENERAL_UNIFIED))
    ) or (
        small_mode in {"full", "reduced"} and _verified_prepayment_history(filed, VAT_SMALL_UNIFIED)
    )
    invoice_key = VAT_SPECIAL_INVOICE_INPUT.key
    special_invoice_input = any(item.amounts.get(invoice_key) for item in filed)
    valid_invoice_history = closing is not None and all(
        invoice_key in item.amounts and 0 <= item.amounts[invoice_key] <= item.amounts[VAT_CARRY_KEYS["input"]]
        for item in filed
    )
    stamp_scope = stamp_topics(key for item in filed for key in item.amounts)
    stamp_settlement = _stamp_settlement_fields(filed) if STAMP in taxes and STAMP_MAIN in layouts else frozenset()
    form = filing_fields(taxes, layouts, carry=closing is not None, carry_sales=True, stamp_scope=stamp_scope,
                         prepayment=prepayment, input_transfer=input_transfer, unified_rates=unified_rates,
                         special_invoice_input=special_invoice_input, stamp_settlement=stamp_settlement)
    history = _comparable_history(history, layouts)
    catalog = {code: row.name for ledger, _ in history for code, row in ledger.accounts.items()}
    source = history[0][0].source_kind
    cutoff = history[-1][0].period
    prior_rules = {}
    for prior in previous:
        if (not taxpayer or prior.taxpayer != taxpayer or prior.ledger_source != source
                or prior.periods[-1][4] != cutoff[4] or prior.periods[-1] > cutoff):
            continue
        for rule in prior.rules:
            tax = FORM_BY_KEY[rule.field].tax
            if tax in taxes and (tax == STAMP or prior.small_vat_mode == small_mode):
                prior_rules[rule.field] = (prior.periods[-1], rule.formula)
    # The model reads the actual chart before any prefix-based candidate search.
    proposals = {}
    if discovery is not None:
        eligible = [spec for spec in form if accepts_company_formula(spec)
                    and all(spec.key in row.amounts for _, row in history)]
        targets = {s.key: tuple(row.amounts[s.key] for _, row in history) for s in eligible}
        proposals = discovery.discover(eligible, [book for book, _ in history], targets)
    note_refs = {}
    candidates_by_field = {}
    ranked_formulas = {}
    payload = []
    match_limits = set()
    with_credit = {account_ref(account.code, "debit") for ledger, _ in history
                   for account in ledger.accounts.values() if account.credit}
    reversed_prepayment = (
        set().union(*(tax_refs_with_opposite_activity(ledger) for ledger, _ in history)) if prepayment else set()
    )
    for spec in form:
        learned = proposals.get(spec.key)
        if discovery is not None and (spec.tax, spec.key) in discovery.blocked:
            continue
        if has_carry and closing is None and spec.key in {"vat_input_tax", "vat_due"}:
            continue
        if spec.key == STAMP_RENT.base and any(item.amounts.get(spec.key, 0) < 0 for item in filed):
            continue
        if spec == VAT_SPECIAL_INVOICE_INPUT and not valid_invoice_history:
            continue
        try:
            if spec == VAT_INPUT_TRANSFER:
                matches, labels = transfer_matches, transfer_labels
            elif spec == VAT_PREPAYMENT and not any(item.amounts[spec.key] for item in filed):
                matches, labels = _verified_zero_account(
                    history, matches_account=lambda code, name: account_matches(VAT_PREPAYMENT, code, name),
                    activity=prepayment_activity, side="credit",
                )
            elif spec.key == VAT_CARRY_KEYS["input"] and all(item.amounts.get(spec.key) == 0 for item in filed):
                matches, labels = _verified_zero_account(history, matches_account=is_vat_input_total,
                                                         activity=vat_input_activity, side="debit")
            else:
                matches, labels = find_candidates(spec, history)
        except CandidateSearchLimit:
            match_limits.add(spec.key + MATCH_LIMIT_SUFFIX)
            if not learned:
                continue
            matches, labels = [], {}
        if learned:
            checks = tuple(HistoricalCheck(period=book.period, expected=row.amounts[spec.key],
                                           calculated=learned.apply(book)) for book, row in history)
            primary = Candidate(learned.formula, learned.expression.inputs, Decimal(1), checks, Decimal(0))
            matches = [primary, *(m for m in matches if m.formula != primary.formula and not m.loo_error
                                   and all(c.expected == c.calculated for c in m.checks))]
            labels.update(learned.labels)
        if spec.key in VAT_ACTIVITY_KEYS:
            matches = [match for match in matches if match.sources]
        if spec == VAT_SPECIAL_INVOICE_INPUT or (spec.key in stamp_settlement and spec.direct_account):
            matches = [match for match in matches if match.formula not in with_credit]
        if spec == VAT_PREPAYMENT:
            matches = [match for match in matches if match.formula not in reversed_prepayment]
        if spec.key in stamp_settlement and spec.form_sources:
            matches = [match for match in matches if match.formula == stamp_payable_formula(spec)
                       and match.loo_error == 0]
        if spec.direct_account:
            matches = _unique_direct_match(matches)
        if matches:
            habit_ref = None
            # Include a revalidated prior choice before truncating the model's candidate list.
            if offline or share_notes or spec.key in prior_rules:
                preferred, habit_ref = _offline_preference(spec, matches, notes, prior_rules.get(spec.key))
                if preferred is not None:
                    matches = [preferred, *(match for match in matches if match is not preferred)]
            candidates = {f"c{index}": candidate
                          for index, candidate in enumerate(matches[:MAX_PRESENTED_CANDIDATES], 1)}
            candidates_by_field[spec.key] = candidates
            ranked_formulas[spec.key] = [match.formula for match in matches[:MAX_RULE_ALTERNATIVES + 1]]
            entry = _candidate_payload(spec.key, candidates, labels, len(matches), source)
            if learned:
                entry['company_proposal'] = next((key for key, c in candidates.items()
                                                   if c.formula == learned.formula), None)
            if habit_ref:
                entry['habit_ref'] = habit_ref
            if spec.key in prior_rules:
                period, old_formula = prior_rules[spec.key]
                matched = next((key for key, c in candidates.items() if c.formula == old_formula), None)
                entry['previous'] = {'through': period, 'candidate_id': matched}
            hits = notes.search(spec, (labels[ref] for c in candidates.values() for ref in c.sources))
            if hits:
                note_refs[spec.key] = '、'.join(hit['ref'] for hit in hits)
                if share_notes:
                    entry['notes'] = hits
            payload.append(entry)
    if offline:
        decisions, compiler = _offline_decisions(payload), "deterministic-offline"
    elif payload and reviewer is not None:
        decisions, compiler = reviewer(payload), f'llm:{model}'
        if decisions.keys() != candidates_by_field.keys():
            raise ValueError('模型返回的栏位与候选范围不一致。')
    elif payload:
        decisions, compiler = _llm_decisions(payload, client, model)
    else:
        decisions, compiler = {}, "no-verified-candidates"

    counts = {entry["field"]: entry["candidate_count"] for entry in payload}
    rules = {}
    for spec in form:
        decision = decisions.get(spec.key)
        if decision is None or decision.candidate_id is None:
            continue
        candidate = candidates_by_field[spec.key].get(decision.candidate_id)
        explanation = decision.explanation.strip()
        if candidate is None or not explanation:
            raise ValueError(f"模型对“{spec.label}”返回了未知候选或空解释。")
        evidence = []
        if spec.key in prior_rules:
            period, old_formula = prior_rules[spec.key]
            if old_formula != candidate.formula:
                raise ValueError(f'“{spec.label}”候选与截至 {period} 的旧公式不同，请人工复核。'
                                 '原规则保留，可使用独立工作区或新的 --rules 文件比较新旧口径。')
            evidence.append(f'沿用截至 {period} 的同企业公式，已重新回测。')
        if spec.key in note_refs:
            scope = '模型可见' if share_notes else '仅本地'
            evidence.append(f'相关笔记（{scope}）{note_refs[spec.key]}。')
        if evidence:
            suffix = ' '.join(evidence)
            explanation = explanation[:599 - len(suffix)] + ' ' + suffix
        if spec.form_sources and not set(candidate.sources) <= {form_ref(field) for field in rules}:
            continue
        if spec.key in stamp_settlement and spec.form_sources:
            due, relief, paid = (rules[key] for key in spec.form_sources)
            base, = FORM_BY_KEY[due.field].form_sources
            if relief.formula == paid.formula or any(
                money(b.calculated * due.tax_rate) - r.calculated - p.calculated != expected.expected
                for b, r, p, expected in zip(rules[base].backtest, relief.backtest, paid.backtest, candidate.checks)
            ):
                continue
        confidence = min(decision.confidence, AMBIGUOUS_CONFIDENCE) if counts[spec.key] > 1 else decision.confidence
        learned = proposals.get(spec.key)
        if learned and learned.formula != candidate.formula:
            discovery.notices.append(f'{spec.label} 提取与复核意见冲突，已留空。')
            continue
        if learned:
            discovery.confirm(learned)
            explanation = (f'{learned.record.status}。{learned.explanation} 复核意见：{explanation}')[:600]
        rules[spec.key] = Rule(
            field=spec.key, formula=candidate.formula,
            company_weights=learned.record.weights if learned else None,
            tax_rate=candidate.coefficient if spec.tax_rate else None,
            confidence=confidence, explanation=explanation, candidate_count=counts[spec.key],
            loo_max_error=candidate.loo_error, backtest=list(candidate.checks),
            alternatives=[formula for formula in ranked_formulas[spec.key] if formula != candidate.formula],
        )
    if VAT_GENERAL_UNIFIED in layouts and VAT_UNIFIED_SALES.key not in rules:
        if total_rule := _verified_sales_sum(history, rules, unified_rates):
            rules[total_rule.field] = total_rule
            match_limits.discard(total_rule.field + MATCH_LIMIT_SUFFIX)
    if closing is None and not (SMALL_LAYOUTS & layouts or VAT_GENERAL_UNIFIED in layouts) and {
        "vat_goods_output", "vat_service_output",
    } <= rules.keys():
        audit, history = _output_audit(history)
        if audit is not None:
            rules[audit.field] = audit
    for spec in form:
        if spec.key in prior_rules and spec.key not in rules:
            raise ValueError(f'“{spec.label}”旧规则本次未获确认。请复核后使用独立工作区或新的 --rules 文件比较。')
    ignored = {*VAT_CARRY_KEYS.values(), VAT_PAYABLE}
    if small_mode is not None:
        ignored |= HISTORICAL_ONLY | UNIFIED_SMALL_HISTORY
    if closing is not None:
        ignored |= VERIFIED_ADJUSTMENTS
    unmapped = {field for _, declaration in history for field in declaration.amounts} - FORM_BY_KEY.keys() - ignored
    unmapped.update(field for field in STAMP_SETTLEMENT_LABELS.keys() - stamp_settlement
                    if any(item.amounts.get(field) for item in filed))
    unmapped.update(match_limits)
    if has_carry and closing is None:
        unmapped.add("vat_carry_unverified")
    if input_transfer and VAT_INPUT_TRANSFER.key not in rules:
        raise ValueError("模型未确认已通过逐期勾稽的进项税额转出科目，请复核或使用离线数学匹配。")
    if reported_transfer and not input_transfer:
        unmapped.add("vat_input_transfer_unverified")
    if VAT_PREPAYMENT.key not in rules and any(item.amounts.get(VAT_PREPAYMENT.key) for item in filed):
        unmapped.add("vat_prepayment_unverified")
    ruleset = RuleSet(
        schema_version=SCHEMA_VERSION, compiler=compiler,
        periods=[ledger.period for ledger, _ in history], account_catalog=dict(sorted(catalog.items())),
        inactive_revenue_accounts=_inactive_revenue_accounts(history),
        burden_threshold=BURDEN_THRESHOLD, historical_tax_burden=baselines,
        rules=list(rules.values()),
        unresolved_fields=[spec.key for spec in form if spec.key not in rules and spec != VAT_INPUT_TRANSFER],
        historical_unmapped_fields=sorted(unmapped),
        source_layouts=sorted(layouts), small_vat_mode=small_mode,
        ledger_source=history[0][0].source_kind, profit_snapshots=snapshots or {},
        vat_filed_closing=closing, vat_opening_evidence=find_opening_evidence(history) if closing is not None else None,
        cumulative_ledger=cumulative or {}, taxpayer=taxpayer,
    )
    return _replay_history(ruleset, history)


def _replay_history(ruleset: RuleSet, history: list[tuple[Ledger, Return]]) -> RuleSet:
    formulas = validate_formulas(ruleset)
    checks: dict[str, list[HistoricalCheck]] = {rule.field: [] for rule in ruleset.rules}
    for ledger, declaration in history:
        for line in calculate_lines(ledger, ruleset, formulas, check_alternatives=False):
            if line.field not in checks:
                continue
            expected = declaration.amounts[target_key(FORM_BY_KEY[line.field])]
            if line.amount is None or abs(line.amount - expected) > FIT_TOLERANCE:
                raise ValueError(f"{ledger.period}“{line.label}”的端到端规则回放超出 {FIT_TOLERANCE} 元。")
            checks[line.field].append(HistoricalCheck(
                period=ledger.period, expected=expected, calculated=line.amount,
            ))
    for rule in ruleset.rules:
        rule.backtest = checks[rule.field]
    return ruleset


def save_rules(path: Path, ruleset: RuleSet) -> None:
    validate_formulas(ruleset)
    atomic_write(path, ruleset.model_dump_json(indent=2) + "\n")


def load_rules(path: Path) -> RuleSet:
    return parse_rules(read_path(path))


def _upgrade_stamp_rate(ruleset: RuleSet) -> None:
    """Accept an old rounded slope only when both formulas reproduce every filed cent."""
    if any('company_weights' in rule.model_fields_set for rule in ruleset.rules):
        return
    by_field = {rule.field: rule for rule in ruleset.rules}
    due, base = by_field.get(STAMP_GOODS.due), by_field.get(STAMP_GOODS.base)
    if not due or not base or due.tax_rate is None or due.tax_rate == STAMP_GOODS.rate:
        return
    source = form_ref(STAMP_GOODS.base)
    if (not 0 < due.tax_rate <= 1 or due.candidate_count != 1 or due.loo_max_error > FIT_TOLERANCE
            or due.formula != rate_formula(source, due.tax_rate) or len(base.backtest) != len(due.backtest)):
        return  # Normal structure validation below will reject this rule.
    for basis, charged in zip(base.backtest, due.backtest):
        if (basis.period != charged.period or basis.expected != basis.calculated or basis.expected < 0
                or charged.expected != charged.calculated or money(basis.expected * due.tax_rate) != charged.expected
                or money(basis.expected * STAMP_GOODS.rate) != charged.expected):
            return
    due.tax_rate = STAMP_GOODS.rate
    due.formula = rate_formula(source, STAMP_GOODS.rate)
    due.loo_max_error = Decimal(0)
    due.explanation = ('旧版拟合税率已按 0.03% 逐期核对后更新。' + due.explanation)[:600]


def parse_rules(data: bytes) -> RuleSet:
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("规则文件大小超过 10 MiB。")
    try:
        ruleset = RuleSet.model_validate_json(data)
    except ValidationError as exc:
        raise ValueError("rules.json 文件格式不符合规则结构。") from exc
    _upgrade_stamp_rate(ruleset)
    validate_formulas(ruleset)
    return ruleset
