"""Search bounded signed combinations and one-parameter proportional regressions."""

from collections.abc import Iterator
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from itertools import combinations, product

import numpy as np

from .formula import rate_formula
from .schema import (
    FIT_TOLERANCE, FORM_BY_KEY, PROFIT_REVENUE, STAMP_GOODS, FieldSpec, HistoricalCheck,
    Ledger, MAX_HISTORY, MIN_HISTORY, Return,
    account_matches, account_ref, form_ref, is_stamp_purchase_basis, merge_returns, money, target_key,
)

COEFFICIENT_UNIT = Decimal("0.0000000000000001")
MAX_COEFFICIENT = Decimal(100)
PAIR_SCREEN_THRESHOLD = 48
PAIR_BATCH_SIZE = 32
MAX_SCREENED_PAIR_REPLAYS = 30_000
MAX_PRESENTED_CANDIDATES = 6
MIN_DISTINCT_FIT_AMOUNTS = 3
CENTS_PER_UNIT = 100
# Cent rounding can add up to half a cent to the accepted backtest difference.
SCREEN_TOLERANCE_CENTS = float(FIT_TOLERANCE * CENTS_PER_UNIT + Decimal("0.5"))


@dataclass(frozen=True)
class Feature:
    ref: str
    label: str
    values: tuple[Decimal, ...]


@dataclass(frozen=True)
class Candidate:
    formula: str
    sources: tuple[str, ...]
    coefficient: Decimal
    checks: tuple[HistoricalCheck, ...]
    loo_error: Decimal


class CandidateSearchLimit(ValueError):
    """The remaining candidates for a single field exceed the replay limit."""


Term = tuple[tuple[Feature, ...], tuple[int, ...]]


def pair_history(ledgers: list[Ledger], returns: list[Return]) -> list[tuple[Ledger, Return]]:
    by_ledger = {item.period: item for item in ledgers}
    if len(by_ledger) != len(ledgers):
        raise ValueError("历史余额表每个期间只能有一份。")
    by_return: dict[str, Return] = {}
    for item in returns:
        if item.period in by_return:
            item = merge_returns(by_return[item.period], item)
        by_return[item.period] = item
    if by_ledger.keys() != by_return.keys():
        missing_returns = "、".join(sorted(by_ledger.keys() - by_return.keys())) or "无"
        missing_ledgers = "、".join(sorted(by_return.keys() - by_ledger.keys())) or "无"
        raise ValueError(f"历史期间不匹配。缺申报表：{missing_returns}，缺余额表：{missing_ledgers}。")
    if not MIN_HISTORY <= len(by_ledger) <= MAX_HISTORY:
        raise ValueError(f"需要 {MIN_HISTORY} 至 {MAX_HISTORY} 个历史期间。")
    if len({period[4] for period in by_ledger}) != 1:
        raise ValueError("同一套规则的训练期间须统一为月度或季度。")
    return [(by_ledger[period], by_return[period]) for period in sorted(by_ledger)]


def _account_features(spec: FieldSpec, history: list[tuple[Ledger, Return]]) -> list[Feature]:
    shared = set.intersection(*(ledger.accounts.keys() - ledger.incomplete_accounts.keys() for ledger, _ in history))
    features = []
    for code in sorted(shared):
        name = history[-1][0].accounts[code].name
        if not account_matches(spec, code, name):
            continue
        if spec.direct_account and any(ledger.accounts[code].name != name for ledger, _ in history):
            continue
        for side in spec.sides:
            values = tuple(getattr(ledger.accounts[code], side) for ledger, _ in history)
            if any(values):
                label = "当期发生额" if code == PROFIT_REVENUE else ("借方" if side == "debit" else "贷方")
                features.append(Feature(account_ref(code, side), f"{code} {name} · {label}", values))
    return features


def _screened_pairs(features: list[Feature], targets: tuple[Decimal, ...], max_rate: float) -> Iterator[Term]:
    # Integer cents are exactly representable over the supported ledger range.
    movements = np.asarray([[value * CENTS_PER_UNIT for value in feature.values]
                            for feature in features], dtype=np.float64)
    desired = np.asarray([value * CENTS_PER_UNIT for value in targets], dtype=np.float64)
    target_low, target_high = desired - SCREEN_TOLERANCE_CENTS, desired + SCREEN_TOLERANCE_CENTS
    zero_tolerated = np.abs(desired) <= SCREEN_TOLERANCE_CENTS
    indexes = np.arange(len(features))
    pending = 0
    for start in range(0, len(features), PAIR_BATCH_SIZE):
        stop = start + PAIR_BATCH_SIZE
        left = movements[start:stop, None, :]
        left_indexes = indexes[start:stop, None]
        for sign in (1, -1):
            net = left + sign * movements
            # Zero movements yield an unbounded interval only when the target is within tolerance of zero.
            at_zero = net == 0
            a = np.divide(target_low, net, out=np.empty_like(net), where=~at_zero)
            b = np.divide(target_high, net, out=np.empty_like(net), where=~at_zero)
            np.copyto(a, np.where(zero_tolerated, -np.inf, np.inf), where=at_zero)
            np.copyto(b, np.where(zero_tolerated, np.inf, np.inf), where=at_zero)
            # Outward rounding keeps this a necessary condition. Decimal replay is authoritative.
            lower = np.nextafter(np.minimum(a, b).max(axis=2), -np.inf)
            upper = np.nextafter(np.maximum(a, b).min(axis=2), np.inf)
            distinct = left_indexes < indexes if sign == 1 else left_indexes != indexes
            rows, columns = np.nonzero(distinct & (lower <= upper) & (lower <= max_rate) & (upper > 0))
            pending += len(rows)
            if pending > MAX_SCREENED_PAIR_REPLAYS:
                raise CandidateSearchLimit("本栏位需要回测的组合过多，无法确认唯一可靠的映射。")
            for row, column in zip(rows, columns):
                yield (features[start + row], features[column]), (1, sign)


def _term_groups(spec: FieldSpec, features: list[Feature], targets: tuple[Decimal, ...]) -> Iterator[Term]:
    if not spec.form_sources and not spec.direct_account and len(features) > PAIR_SCREEN_THRESHOLD:
        for feature in features:
            yield (feature,), (1,)
        yield from _screened_pairs(features, targets, 1 if spec.tax_rate else float(MAX_COEFFICIENT))
        return
    max_terms = len(spec.form_sources) if spec.form_sources else (1 if spec.direct_account else 2)
    sizes = (max_terms,) if spec.form_sources else range(1, max_terms + 1)
    for size in sizes:
        for group in combinations(features, size):
            for signs in product((1, -1), repeat=size - 1):
                yield group, (1, *signs)
                if size == 2 and signs == (-1,):
                    yield group[::-1], (1, *signs)


def _fit(values: tuple[Decimal, ...], targets: tuple[Decimal, ...]) -> Decimal | None:
    denominator = sum(value * value for value in values)
    if not denominator:
        return None
    slope = sum(value * target for value, target in zip(values, targets)) / denominator
    if not 0 < slope <= MAX_COEFFICIENT:
        return None
    return slope.quantize(COEFFICIENT_UNIT, rounding=ROUND_HALF_UP) or None


def _candidate(
    features: tuple[Feature, ...], signs: tuple[int, ...], scaled: bool,
    targets: tuple[Decimal, ...], periods: tuple[str, ...],
    fixed_rate: Decimal | None = None,
    direct_account: bool = False,
    added_basis: Feature | None = None,
) -> Candidate | None:
    values = tuple(sum(sign * value for sign, value in zip(signs, row))
                   for row in zip(*(feature.values for feature in features)))
    exact_mapping = direct_account or fixed_rate is not None
    if not exact_mapping and len(set(values)) < MIN_DISTINCT_FIT_AMOUNTS:
        return None
    coefficient = fixed_rate if fixed_rate is not None else (_fit(values, targets) if scaled else Decimal(1))
    if coefficient is None:
        return None
    if added_basis is None:
        filed = targets
        predictions = tuple(money(value * coefficient) for value in values)
    else:
        filed = tuple(target + addition for target, addition in zip(targets, added_basis.values))
        predictions = tuple(money(value * coefficient + addition) for value, addition in zip(values, added_basis.values))
    if (exact_mapping and predictions != filed) or (fixed_rate is not None and min(values) < 0):
        return None
    if any(abs(target - predicted) > FIT_TOLERANCE for target, predicted in zip(filed, predictions)):
        return None
    loo_error = Decimal(0)
    for index, (value, target) in enumerate(zip(values, targets)):
        holdout_fit = _fit(values[:index] + values[index + 1:],
                           targets[:index] + targets[index + 1:]) if scaled and fixed_rate is None else coefficient
        if holdout_fit is None:
            return None
        loo_error = max(loo_error, abs(money(value * holdout_fit) - target))
    if loo_error > FIT_TOLERANCE:
        return None
    expression = features[0].ref
    for feature, sign in zip(features[1:], signs[1:]):
        expression += f" {'+' if sign == 1 else '-'} {feature.ref}"
    if len(features) > 1 and coefficient != 1:
        expression = f"({expression})"
    refs = tuple(feature.ref for feature in features)
    expression = rate_formula(expression, coefficient)
    if added_basis:
        expression += f" + {added_basis.ref}"
        refs += (added_basis.ref,)
    return Candidate(
        expression,
        refs,
        coefficient,
        tuple(HistoricalCheck(period=period, expected=target, calculated=predicted)
              for period, target, predicted in zip(periods, filed, predictions)),
        loo_error,
    )


def _purchase_features(history: list[tuple[Ledger, Return]]) -> Iterator[Feature]:
    first = history[0][0]
    for code, source in sorted(first.accounts.items()):
        if not is_stamp_purchase_basis(code, source.name):
            continue
        accounts = [ledger.accounts.get(code) for ledger, _ in history if code not in ledger.incomplete_accounts]
        if len(accounts) != len(history) or any(account is None or account.name != source.name
                                               or account.credit or account.debit < 0 for account in accounts):
            continue
        values = tuple(account.debit for account in accounts)
        if len(set(values)) >= MIN_DISTINCT_FIT_AMOUNTS:
            yield Feature(account_ref(code, "debit"), f"{code} {source.name} · 借方", values)


def find_candidates(
    spec: FieldSpec, history: list[tuple[Ledger, Return]],
) -> tuple[list[Candidate], dict[str, str]]:
    key = target_key(spec)
    if any(key not in declaration.amounts for _, declaration in history):
        return [], {}
    targets = tuple(declaration.amounts[key] for _, declaration in history)
    periods = tuple(ledger.period for ledger, _ in history)
    if spec.allow_zero and not any(targets):
        return [Candidate("0", (), Decimal(0), tuple(
            HistoricalCheck(period=period, expected=target, calculated=target)
            for period, target in zip(periods, targets)
        ), Decimal(0))], {}
    if not (spec.direct_account or spec.fixed_rate is not None) and len(set(targets)) < MIN_DISTINCT_FIT_AMOUNTS:
        return [], {}
    if spec.form_sources:
        features = [
            Feature(form_ref(field), FORM_BY_KEY[field].label,
                    tuple(item.amounts[field] for _, item in history))
            for field in spec.form_sources if all(field in item.amounts for _, item in history)
        ]
    else:
        features = _account_features(spec, history)
    labels = {feature.ref: feature.label for feature in features}
    matches: dict[str, Candidate] = {}
    for group, signs in _term_groups(spec, features, targets):
        fit_scale = len(group) < 3 and not spec.direct_account and spec.fixed_rate is None
        for scaled in (False, True) if fit_scale else (False,):
            match = _candidate(group, signs, scaled, targets, periods, fixed_rate=spec.fixed_rate,
                               direct_account=spec.direct_account)
            if match and (not spec.tax_rate or match.coefficient <= 1):
                matches[match.formula] = match
    if spec.key == STAMP_GOODS.base:
        purchases = list(_purchase_features(history))
        sales_credits = [sales for sales in features if sales.ref.endswith("_credit") and min(sales.values) >= 0]
        if len(purchases) * len(sales_credits) > MAX_SCREENED_PAIR_REPLAYS:
            raise CandidateSearchLimit("采购与销售科目组合过多，无法确认买卖合同的计税依据。")
        for purchase in purchases:
            labels[purchase.ref] = purchase.label
            residual = tuple(total - value for total, value in zip(targets, purchase.values))
            if not any(residual):
                match = _candidate((purchase,), (1,), False, targets, periods, direct_account=True)
                if match:
                    matches[match.formula] = match
                continue
            if min(residual) < 0 or len(set(residual)) < MIN_DISTINCT_FIT_AMOUNTS:
                continue
            for sales in sales_credits:
                match = _candidate((sales,), (1,), True, residual, periods, added_basis=purchase)
                if match and match.coefficient <= 1:
                    matches[match.formula] = match
    return sorted(matches.values(), key=lambda item: (
        item.loo_error, len(item.sources), abs(item.coefficient - 1), item.formula
    )), labels
