"""Exact local weights for one or two preselected account series."""

from decimal import Decimal
from fractions import Fraction
from itertools import combinations
from math import gcd

from .schema import CENT, MAX_HISTORY, MIN_HISTORY, MONEY_LIMIT

_SCALE = 1_000_000
_MAX_ALTERNATIVE_FITS = 512


def _cents(values: tuple[Decimal, ...]) -> tuple[int, ...] | None:
    result = []
    for value in values:
        if not isinstance(value, Decimal) or not value.is_finite():
            return None
        if value.is_zero():
            result.append(0)
            continue
        if not CENT <= value.copy_abs() <= MONEY_LIMIT:
            return None
        numerator, denominator = value.as_integer_ratio()
        cents, remainder = divmod(numerator * 100, denominator)
        if remainder:
            return None
        result.append(cents)
    return tuple(result)


def _solve(rows: tuple[tuple[int, ...], ...]) -> tuple[Fraction, ...] | None:
    """Use the first independent period(s). Each row ends with the target."""
    if len(rows[0]) == 2:
        for x, y in rows:
            if x:
                return (Fraction(y, x),)
    else:
        for (a, b, y), (c, d, z) in combinations(rows, 2):
            determinant = a * d - b * c
            if determinant:
                return (Fraction(y * d - b * z, determinant), Fraction(a * z - y * c, determinant))
    return None


def fit_weights(
    columns: tuple[tuple[Decimal, ...], ...], targets: tuple[Decimal, ...],
) -> tuple[Decimal, ...] | None:
    """Return exact weights in column order, or None without a stable unique fit.

    Inputs are aligned by period. A match only after rounding is insufficient.
    """
    if not isinstance(columns, tuple) or len(columns) not in (1, 2):
        return None
    if not isinstance(targets, tuple) or not MIN_HISTORY <= len(targets) <= MAX_HISTORY:
        return None
    series = []
    for values in (*columns, targets):
        if not isinstance(values, tuple) or len(values) != len(targets):
            return None
        cents = _cents(values)
        if cents is None or len(set(cents)) < 2:
            return None
        series.append(cents)

    rows = tuple(zip(*series))
    weights = _solve(rows)
    if weights is None or any(not 0 < w <= 1 or _SCALE % w.denominator for w in weights):
        return None
    for i, row in enumerate(rows):
        # A single influential period must never be needed to identify the weights.
        if _solve(rows[:i] + rows[i + 1:]) != weights:
            return None
        if sum(x * w for x, w in zip(row[:-1], weights)) != row[-1]:
            return None

    # The divisibility check guarantees whole millionths. Decimal construction
    # from a string, unlike division, also works with a low caller precision.
    return tuple(Decimal(f'{int(w * _SCALE)}e-6') for w in weights)


def has_alternative(
    columns: dict[str, tuple[Decimal, ...]], targets: tuple[Decimal, ...], selected: dict[str, Decimal],
) -> bool:
    """Veto ambiguous two-source fits without selecting or returning another rule.

    Invalid inputs and an exhausted replay budget also veto the proposed rule.
    """
    if not isinstance(targets, tuple) or not MIN_HISTORY <= len(targets) <= MAX_HISTORY:
        return True
    y = _cents(targets)
    if y is None or len(set(y)) < 2:
        return True
    if not isinstance(columns, dict) or not isinstance(selected, dict) or not selected.keys() <= columns.keys():
        return True
    if len(selected) != 2 or any(not isinstance(w, Decimal) or not w.is_finite() for w in selected.values()):
        return True

    return _check_alternatives(columns, targets, selected, y, require_confirmation=True)


def ambiguous_weights(
    columns: dict[str, tuple[Decimal, ...]], targets: tuple[Decimal, ...], selected: dict[str, Decimal],
) -> bool:
    """Check a supplied formula for interchangeable inputs and exact alternatives.

    Rounded, signed and longer formulas only get the identical-series check.
    Their historical replay remains the caller's responsibility.
    """
    if not isinstance(columns, dict) or not isinstance(selected, dict) or not isinstance(targets, tuple):
        return True
    if not selected or not selected.keys() <= columns.keys():
        return True
    if any(not isinstance(w, Decimal) or not w.is_finite() for w in selected.values()):
        return True
    for values in columns.values():
        if not isinstance(values, tuple) or any(not isinstance(v, Decimal) or not v.is_finite() for v in values):
            return True
    used = {columns[name] for name in selected}
    if any(values in used for name, values in columns.items() if name not in selected):
        return True
    if len(selected) > 2 or any(w <= 0 for w in selected.values()):
        return False
    if not MIN_HISTORY <= len(targets) <= MAX_HISTORY:
        return False
    y = _cents(targets)
    if y is None or len(set(y)) < 2:
        return False
    weights = tuple(Fraction(w) for w in selected.values())
    inputs = tuple(_cents(columns[name]) for name in selected)
    if any(values is None or len(values) != len(y) for values in inputs):
        return True
    for row, expected in zip(zip(*inputs), y):
        if sum(x * w for x, w in zip(row, weights)) != expected:
            return False
    # Explicit weights can replay exactly even when the selected columns
    # are dependent. Only the competing fit needs to be independently stable.
    return _check_alternatives(columns, targets, selected, y, require_confirmation=False)


def _check_alternatives(
    columns: dict[str, tuple[Decimal, ...]], targets: tuple[Decimal, ...], selected: dict[str, Decimal],
    y: tuple[int, ...], *, require_confirmation: bool,
) -> bool:
    pivot = next(i for i, amount in enumerate(y) if amount)
    groups: dict[tuple[int, ...], list[str]] = {}
    remaining = _MAX_ALTERNATIVE_FITS
    confirmed = False
    for name, values in columns.items():
        if not isinstance(values, tuple) or len(values) != len(y):
            return True
        x = _cents(values)
        if x is None:
            return True
        if len(set(x)) < 2:
            continue

        # R(x) = y[p] x - x[p] y eliminates the target. For positive weights
        # a,b with y = ax + bz, aR(x) + bR(z) = 0. Nonzero residuals must
        # therefore have opposite primitive directions. A zero residual can
        # only give a single-source fit, since two such columns lack rank.
        residual = tuple(y[pivot] * xi - x[pivot] * yi for xi, yi in zip(x, y))
        divisor = gcd(*residual)
        if divisor:
            direction = tuple(v // divisor for v in residual)
            opposite = tuple(-v for v in direction)
            candidates = ((other, name) for other in groups.get(opposite, ()))
            groups.setdefault(direction, []).append(name)
        else:
            candidates = ((name,),)

        for names in candidates:
            if not remaining:
                return True
            remaining -= 1
            weights = fit_weights(tuple(columns[key] for key in names), targets)
            if weights is None:
                continue
            if dict(zip(names, weights)) != selected:
                return True
            confirmed = True
    return require_confirmation and not confirmed
