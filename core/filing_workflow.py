"""Pair historical tax schedules and route new ledgers to matching rules."""

from dataclasses import dataclass, replace
from decimal import Decimal
from collections.abc import Collection, Iterable, Mapping

from .cumulative_ledgers import is_cumulative_ledger, latest_snapshots, prepare_cumulative_ledgers
from .periods import MONTHS_PER_QUARTER, open_quarter_months
from .review_notes import ReviewNotes
from .rule_compiler import compile_rules
from .profit_periods import prepare_profit_inputs, profit_snapshots
from .schema import (
    DUE_FIELDS, LAYOUT_TAX, LEDGER_SOURCE, MAX_HISTORY, MIN_HISTORY, PROFIT_SOURCE, STAMP,
    Account, Ledger, MonthlySnapshot, Return, RuleSet, SourceKind, field_tax, ledger_from_snapshot,
    merge_returns,
    stamp_due_total,
)
from .tax_executor import Draft, execute
from .taxpayer import filing_identity, same_taxpayer

Rules = tuple[RuleSet, ...]


class IncompleteHistory(ValueError):
    """Missing evidence that a later import can complete."""


def validate_rulebook(rules: Rules) -> None:
    if not 1 <= len(rules) <= len(DUE_FIELDS):
        raise ValueError("企业规则集的数量无效。")
    same_taxpayer(rule.taxpayer for rule in rules)
    covered: set[str] = set()
    for ruleset in rules:
        ruleset.validate_structure()
        taxes = ruleset.historical_tax_burden.keys()
        if covered & taxes:
            raise ValueError("同一企业规则文件的同一税种只能有一套期间口径。")
        covered.update(taxes)


def _ledger_index(ledgers: Iterable[Ledger]) -> dict[str, Ledger]:
    index = {}
    for ledger in ledgers:
        if ledger.period in index:
            raise ValueError(f"{ledger.period}科目余额表重复。每个期间只接收一份。")
        index[ledger.period] = ledger
    return index


def _return_index(returns: list[Return]) -> dict[str, Return]:
    index = {}
    for item in returns:
        previous = index.get(item.period)
        index[item.period] = merge_returns(previous, item) if previous is not None else item
    return index


def quarter_for_month(month: str) -> str:
    quarter = (int(month[5:]) - 1) // MONTHS_PER_QUARTER + 1
    return f"{month[:4]}Q{quarter}"


def _months(quarter: str) -> tuple[str, ...]:
    end = int(quarter[5:]) * MONTHS_PER_QUARTER
    return tuple(f"{quarter[:4]}M{number:02d}" for number in range(end - MONTHS_PER_QUARTER + 1, end + 1))


def _aggregate_quarter(period: str, ledgers: list[Ledger]) -> Ledger:
    kinds = {ledger.source_kind for ledger in ledgers}
    if len(kinds) != 1:
        raise ValueError(f"{period} 月度资料混用了科目余额表和利润表，无法合计。")
    accounts: dict[str, Account] = {}
    for ledger in ledgers:
        for code, current in ledger.accounts.items():
            previous = accounts.get(code)
            if previous is None:
                accounts[code] = current
                continue
            if previous.name != current.name:
                raise ValueError(f"{period}跨月合计无法确认科目 {code} 的名称，请提供季度余额表。")
            accounts[code] = Account(code, current.name, current.debit + previous.debit,
                                     current.credit + previous.credit)
    origins = sorted({part for ledger in ledgers for part in (ledger.source_periods or (ledger.period,))})
    missing: dict[str, list[str]] = {}
    for ledger in ledgers:
        for code in accounts.keys() - ledger.accounts.keys():
            missing.setdefault(code, []).append(ledger.period)
    incomplete = {code: tuple(months) for code, months in missing.items()}
    identities = [ledger.taxpayer_identity for ledger in ledgers if ledger.taxpayer_identity is not None]
    identity = filing_identity((item.number for item in identities), (item.name for item in identities))
    first = ledgers[0]
    opening = {code: amount for code, amount in first.opening_balances.items() if code not in incomplete}
    return Ledger(period, accounts, tuple(origins), source_kind=ledgers[0].source_kind,
                  incomplete_accounts=incomplete, taxpayer=same_taxpayer(item.taxpayer for item in ledgers),
                  taxpayer_identity=identity, opening_balances=opening,
                  opening_source_period=first.period if opening else None)


def _matching_ledger(period: str, index: dict[str, Ledger], source: SourceKind) -> Ledger:
    if period in index:
        return index[period]
    report = "科目余额表" if source == LEDGER_SOURCE else "利润表"
    if period[4] == "M":
        raise ValueError(f"缺少 {period} 月度{report}。")
    months = _months(period)
    missing = [month for month in months if month not in index]
    if missing:
        raise ValueError(f"{period} 缺少季度{report}，或补齐月度资料：{'、'.join(missing)}。")
    return _aggregate_quarter(period, [index[month] for month in months])


def _tax_of(item: Return, key: str) -> str | None:
    return item.tax_by_field.get(key) or field_tax(key)


def _returns_for(returns: list[Return], taxes: frozenset[str]) -> list[Return]:
    result = []
    for item in returns:
        amounts = {key: value for key, value in item.amounts.items() if _tax_of(item, key) in taxes}
        # Keep unresolved fields visible when a source does not identify their supported tax.
        amounts.update((key, value) for key, value in item.amounts.items()
                       if _tax_of(item, key) not in DUE_FIELDS)
        result.append(Return(item.period, amounts,
                             frozenset(layout for layout in item.source_layouts if LAYOUT_TAX[layout] in taxes),
                             taxpayer=item.taxpayer))
    return result


def _open_quarter_snapshots(periods: tuple[str, ...], original: dict[str, Ledger]) -> dict[str, MonthlySnapshot]:
    months, previous = open_quarter_months(periods[-1])
    if not months:
        return {}
    selected = {period: original[period] for period in months if period in periods}
    first = selected.get(months[0])
    if first is not None and first.cumulative and previous is not None:
        prior = original.get(previous)
        if prior is not None and prior.cumulative and prior.source_kind == first.source_kind:
            selected[previous] = prior
    return {period: MonthlySnapshot.capture(item) for period, item in sorted(selected.items())}


def _training_ledgers(
    periods: tuple[str, ...], source: SourceKind, accounts: dict[str, Ledger], pending: dict[str, str],
) -> list[Ledger]:
    selected = []
    missing = []
    for period in periods:
        try:
            selected.append(_matching_ledger(period, accounts, source))
        except ValueError as exc:
            related = (period, *_months(period)) if period[4] == "Q" else (period,)
            reasons = [pending[part] for part in related if part in pending]
            missing.extend(reasons or [str(exc)])
    if missing:
        raise ValueError(" ".join(dict.fromkeys(missing)))
    return selected


def compile_company_rules(ledgers: list[Ledger], returns: list[Return], *, offline: bool,
                          previous: Rules = (), notes: ReviewNotes = ReviewNotes(),
                          share_notes: bool = False, reviewer=None, model: str | None = None,
                          discovery=None) -> Rules:
    validate_input_taxpayer((*ledgers, *returns), previous)
    taxpayer = same_taxpayer(item.taxpayer for item in (*ledgers, *returns))
    declarations = _return_index(returns)
    if not ledgers or not declarations:
        raise ValueError("请同时导入历史科目余额表和历史纳税申报表。")
    originals = {source: _ledger_index(ledger for ledger in ledgers if ledger.source_kind == source)
                 for source in (LEDGER_SOURCE, PROFIT_SOURCE)}
    detailed, ledger_pending = prepare_cumulative_ledgers(list(originals[LEDGER_SOURCE].values()), {})
    profits, profit_pending = prepare_profit_inputs(list(originals[PROFIT_SOURCE].values()), {})
    sources = {LEDGER_SOURCE: (_ledger_index(detailed), ledger_pending),
               PROFIT_SOURCE: (_ledger_index(profits), profit_pending)}
    previous_sources = {tax: rule.ledger_source for rule in previous for tax in rule.historical_tax_burden}
    groups: dict[tuple[tuple[str, ...], SourceKind], set[str]] = {}
    selections: dict[tuple[tuple[str, ...], SourceKind], list[Ledger]] = {}
    selection_errors: dict[tuple[tuple[str, ...], SourceKind], str] = {}
    training_issues = []
    standalone = [period for period, item in declarations.items()
                  if not any(_tax_of(item, key) in DUE_FIELDS for key in item.amounts)]
    if standalone:
        training_issues.append(f"以下期间的申报表未识别到支持的税种：{'、'.join(sorted(standalone))}。")
    for tax, due in DUE_FIELDS.items():
        periods = tuple(sorted(
            period for period, item in declarations.items() if any(_tax_of(item, key) == tax for key in item.amounts)
        ))
        if not periods:
            continue
        if len({period[4] for period in periods}) != 1:
            training_issues.append(f"{tax}历史申报同时包含月度和季度，请使用同一申报期间口径。")
            continue
        if len(periods) < MIN_HISTORY:
            training_issues.append(f"{tax}至少需要 {MIN_HISTORY} 期历史申报表，目前有 {len(periods)} 期。")
        periods = periods[-MAX_HISTORY:]
        absent = [
            period for period in periods
            if (stamp_due_total(declarations[period].amounts) is None if tax == STAMP
                else due not in declarations[period].amounts)
        ]
        if absent:
            training_issues.append(f"{tax}缺少应纳税额栏位的期间：{'、'.join(absent)}。")
        available = [source for source in sources if originals[source]]
        preferred = previous_sources.get(tax)
        if preferred is not None:
            if preferred not in available:
                training_issues.append(f"{tax}本次未提供现有规则使用的财务资料类型，请上传原类型或建立独立工作区。")
                continue
            available = [preferred]
        errors = []
        for source in available:
            group = periods, source
            if group not in selections and group not in selection_errors:
                try:
                    selections[group] = _training_ledgers(periods, source, *sources[source])
                except ValueError as exc:
                    selection_errors[group] = str(exc)
            if group in selection_errors:
                label = "科目余额表" if source == LEDGER_SOURCE else "利润表"
                errors.append(f"{label} · {selection_errors[group]}")
                continue
            for ledger in selections[group]:
                if incomplete := ledger.incomplete_revenue():
                    training_issues.append(f"{tax} {ledger.period} 的历史收入科目月度资料不完整，"
                                           f"无法建立税负基线。{incomplete}。")
            groups.setdefault(group, set()).add(tax)
            break
        else:
            source_note = "同一税种的历史财务资料须统一使用科目余额表或利润表。" if len(available) > 1 else ""
            training_issues.append(f"{tax}缺少同类历史财务资料。{source_note}{' '.join(errors)}")
    if training_issues:
        raise IncompleteHistory("历史资料待补齐。\n\n" + "\n\n".join(training_issues))
    if not groups:
        raise ValueError("历史申报表中找不到已支持的税种或应纳税额栏位。")

    jobs = []
    for (periods, source), taxes in groups.items():
        selected = selections[periods, source]
        original = originals[source]
        source_periods = {period for ledger in selected for period in (ledger.source_periods or (ledger.period,))}
        original_ledgers = list(original.values())
        snapshots = {period: value for period, value in profit_snapshots(original_ledgers).items()
                     if period in source_periods}
        snapshots = {period: snapshots[period] for period in sorted(snapshots)[-MAX_HISTORY:]}
        scope = frozenset(taxes)
        jobs.append((selected, _returns_for([declarations[period] for period in periods], scope), scope,
                     snapshots, latest_snapshots(original_ledgers, source_periods), _open_quarter_snapshots(periods, original)))
    compiled = tuple(compile_rules(ledger_group, tax_returns, offline=offline, taxes=taxes, snapshots=snapshots,
                                   cumulative=ledger_history, previous=previous,
                                   notes=notes, share_notes=share_notes, reviewer=reviewer, model=model,
                                   discovery=discovery).model_copy(
                                       update={"taxpayer": taxpayer, "open_quarter": quarter_months})
                     for ledger_group, tax_returns, taxes, snapshots, ledger_history, quarter_months in jobs)
    validate_rulebook(compiled)
    return compiled


def validate_input_taxpayer(documents: Iterable[Ledger | Return], rules: Rules) -> str | None:
    return same_taxpayer(item.taxpayer for item in (*documents, *rules))


@dataclass(frozen=True)
class FilingDraft:
    draft: Draft
    rules: RuleSet


@dataclass(frozen=True)
class FilingRun:
    drafts: tuple[FilingDraft, ...]
    notices: tuple[str, ...]


def _requested_periods(requested: Collection[str], available: Collection[str], frequency: str) -> set[str]:
    direct = {period for period in requested if period[4] == frequency}
    if frequency == "Q":
        quarters = {quarter_for_month(period) for period in requested if period[4] == "M"}
        direct.update(quarter for quarter in quarters if _months(quarter)[-1] in available)
    return direct


def execute_company(
    ledgers: list[Ledger], rules: Rules, *, supporting_months: tuple[Ledger, ...] = (),
    supporting_profit: tuple[Ledger, ...] = (), filed_balances: Mapping[str, Decimal] | None = None,
    supporting_cumulative: tuple[Ledger, ...] = (),
) -> FilingRun:
    validate_rulebook(rules)
    taxpayer = validate_input_taxpayer((*ledgers, *supporting_months, *supporting_profit, *supporting_cumulative), rules)
    if not ledgers:
        raise ValueError("请上传本期科目余额表或利润表。")
    if any(ledger.source_kind != PROFIT_SOURCE for ledger in supporting_profit):
        raise ValueError("补充利润表的财务资料类型无效。")
    if any(not is_cumulative_ledger(ledger) for ledger in supporting_cumulative):
        raise ValueError("补充账表必须是本年累计科目余额表。")
    if any(ledger.period[4] != "M" or ledger.cumulative for ledger in supporting_months):
        raise ValueError("补充月度发生额账表须使用本期口径。")

    by_source = {source: _ledger_index(ledger for ledger in ledgers if ledger.source_kind == source)
                 for source in (LEDGER_SOURCE, PROFIT_SOURCE)}
    uploaded = by_source[LEDGER_SOURCE].keys() | by_source[PROFIT_SOURCE].keys()
    drafts = []
    notices = []
    for source in dict.fromkeys(rule.ledger_source for rule in rules):
        scoped = tuple(rule for rule in rules if rule.ledger_source == source)
        raw = by_source[source]
        if not raw:
            taxes = "、".join(tax for rule in scoped for tax in rule.historical_tax_burden)
            required = "科目余额表" if source == LEDGER_SOURCE else "利润表"
            missing = {period for rule in scoped for period in _requested_periods(uploaded, uploaded, rule.periods[-1][4])
                       if period > rule.periods[-1]}
            details = f"涉及所属期：{'、'.join(sorted(missing))}。" if missing else ""
            notices.append(f"{taxes}缺少规则要求的本期财务资料类型。请上传{required}。{details}")
            continue
        run = _execute_source(raw, scoped, taxpayer, filed_balances, uploaded=uploaded,
                              supporting_months=tuple(item for item in supporting_months if item.source_kind == source),
                              supporting_profit=supporting_profit if source == PROFIT_SOURCE else (),
                              supporting_cumulative=supporting_cumulative if source == LEDGER_SOURCE else ())
        drafts.extend(run.drafts)
        notices.extend(run.notices)
    if not drafts and not notices:
        notices.append("上传的账表中没有符合规则口径、且晚于历史训练期间的申报期。")
    return FilingRun(tuple(drafts), tuple(notices))


def _execute_source(
    raw: dict[str, Ledger], rules: Rules, taxpayer: str | None, filed_balances: Mapping[str, Decimal] | None, *,
    uploaded: set[str],
    supporting_months: tuple[Ledger, ...], supporting_profit: tuple[Ledger, ...], supporting_cumulative: tuple[Ledger, ...],
) -> FilingRun:
    values_by_period: dict[str, set[Decimal]] = {}
    for rule in rules:
        for period, value in rule.profit_snapshots.items():
            values_by_period.setdefault(period, set()).add(value)
    prior = {period: next(iter(values)) for period, values in values_by_period.items() if len(values) == 1}
    remembered = _ledger_index(supporting_profit)
    cumulative = _ledger_index(supporting_cumulative)
    secondary = _ledger_index(supporting_months)
    anchors = {}
    conflicts = set()
    for rule in rules:
        for period, snapshot in rule.cumulative_ledger.items():
            anchor = ledger_from_snapshot(period, snapshot)
            if period in anchors and anchors[period] != anchor:
                conflicts.add(period)
            anchors[period] = anchor
    needs_quarter = any(rule.periods[-1][4] == "Q" for rule in rules)
    from_training = {
        period: snapshot.restore(period, source_kind=rule.ledger_source)
        for rule in rules if needs_quarter
        for period, snapshot in rule.open_quarter.items()
    }
    recent = secondary | cumulative | raw
    replaced = {period for period, entry in recent.items()
                if entry.source_kind == LEDGER_SOURCE and not entry.cumulative}
    corrected = from_training.keys() & cumulative.keys()
    anchors = {period: item for period, item in anchors.items()
               if period not in (conflicts | replaced | corrected)}
    # Outside an open quarter, prefer the compiled cumulative starting point over older working files.
    superseded = anchors.keys() | conflicts | replaced
    cumulative = {period: item for period, item in cumulative.items() if period not in superseded}
    # Keep the historical months available for the quarter while allowing uploaded corrections to replace them.
    seeded = {period: item for period, item in from_training.items()
              if period not in (recent.keys() | remembered.keys())}
    combined = seeded | cumulative | remembered | raw
    normalized, ledger_pending = prepare_cumulative_ledgers(list(combined.values()), anchors | cumulative)
    prior.update(profit_snapshots(list(remembered.values())))
    for period, entry in (remembered | raw).items():
        if entry.source_kind == PROFIT_SOURCE and not entry.cumulative:
            prior.pop(period, None)
    prepared, profit_pending = prepare_profit_inputs(normalized, prior)
    pending = ledger_pending | profit_pending
    requested = _ledger_index(ledger for ledger in prepared if ledger.period in raw)
    # Normalization errors must surface instead of falling back to old current-period copies.
    replaced_periods = raw.keys() | ledger_pending.keys()
    cached = {period: ledger for period, ledger in secondary.items() if period not in replaced_periods}
    available = cached | _ledger_index(prepared)
    drafts = []
    notices = [notice for period, notice in pending.items() if period in raw]
    for ruleset in rules:
        last = ruleset.periods[-1]
        taxes = "、".join(ruleset.historical_tax_burden)
        required = "科目余额表" if ruleset.ledger_source == LEDGER_SOURCE else "利润表"
        periods = sorted(period for period in _requested_periods(requested, available, last[4]) if period > last)
        expected = _requested_periods(uploaded, uploaded, last[4])
        submitted = _requested_periods(raw, available.keys() | raw.keys(), last[4])
        missing = sorted(period for period in expected - submitted if period > last)
        if missing:
            notices.append(f"{taxes} · {'、'.join(missing)} 未生成草稿，请上传该所属期的{required}。")
        if not missing and not periods and last[4] == "M" and not any(period[4] == "M" for period in raw):
            notices.append(f"{taxes}按月生成。请上传对应月份的{required}。")
        for period in periods:
            try:
                ledger = _matching_ledger(period, available, ruleset.ledger_source)
            except ValueError as exc:
                notices.append(f"{taxes} · {exc}")
                if period[4] == "Q" and period not in available:
                    for month in _months(period):
                        if month not in available and month in pending and pending[month] not in notices:
                            notices.append(pending[month])
                continue
            drafts.append(FilingDraft(execute(replace(ledger, taxpayer=taxpayer), ruleset,
                                             filed_balances=filed_balances), ruleset))
    return FilingRun(tuple(drafts), tuple(notices))
