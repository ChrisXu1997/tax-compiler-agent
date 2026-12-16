"""Evaluate a historically verified small-taxpayer VAT treatment."""

from dataclasses import dataclass
from decimal import Decimal

from .schema import VAT_SMALL_THRESHOLD_SALES, VAT_SMALL_UNIFIED, Return, SmallMode, money

NORMAL_RATE = Decimal("0.03")
REDUCED_RATE = Decimal("0.01")
RELIEF_RATE = NORMAL_RATE - REDUCED_RATE
POLICY_FIRST_YEAR = 2026
POLICY_LAST_YEAR = 2027
THRESHOLD = {"M": Decimal("100000"), "Q": Decimal("300000")}
ROUNDING_TOLERANCE = Decimal("0.02")
HISTORICAL_ONLY = {
    f"vat_small_historical_{key}_{category}"
    for key in ("taxable_sales", "exempt_sales", "gross", "relief", "exempt_tax", "due")
    for category in ("goods", "services")
}
UNIFIED_SMALL_HISTORY = {"vat_small_unified_gross", "vat_small_unified_relief", VAT_SMALL_THRESHOLD_SALES}
ELIGIBILITY_UNMAPPED = {f"vat_small_row_{row}" for row in (4, 7, 11, 12, 13, 19)}


@dataclass(frozen=True)
class SmallAmounts:
    gross: Decimal
    relief: Decimal
    exempt_tax: Decimal
    due: Decimal


def _amounts(mode: SmallMode, sales: Decimal) -> SmallAmounts:
    gross = money(sales * NORMAL_RATE)
    if mode == "exempt":
        return SmallAmounts(Decimal(0), Decimal(0), gross, Decimal(0))
    relief = money(sales * RELIEF_RATE) if mode == "reduced" else Decimal(0)
    return SmallAmounts(gross, relief, Decimal(0), gross - relief)


def _unified_reduced(sales: Decimal) -> SmallAmounts:
    due = money(sales * REDUCED_RATE)
    return SmallAmounts(due, Decimal(0), Decimal(0), due)


def _mode_for_category(declaration: Return, category: str) -> SmallMode | None:
    actual = declaration.amounts
    try:
        taxable, exempt, *observed = [actual[f"vat_small_historical_{key}_{category}"]
                                     for key in ("taxable_sales", "exempt_sales", "gross", "relief", "exempt_tax", "due")]
    except KeyError:
        return "review"
    if min(taxable, exempt, *observed) < 0 or (taxable > 0 and exempt > 0):
        return "review"
    sales = taxable + exempt
    if not sales:
        return "review" if any(observed) else None
    modes: tuple[SmallMode, ...] = ("exempt",) if exempt > 0 and taxable == 0 else ("reduced", "full")
    for mode in modes:
        amounts = _amounts(mode, sales)
        computed = (amounts.gross, amounts.relief, amounts.exempt_tax, amounts.due)
        if all(abs(expected - learned) <= ROUNDING_TOLERANCE for expected, learned in zip(observed, computed)):
            return mode
    return "review"


def _mode_for_return(declaration: Return) -> SmallMode:
    if any(declaration.amounts.get(key) for key in ELIGIBILITY_UNMAPPED):
        return "review"
    if VAT_SMALL_UNIFIED in declaration.source_layouts:
        return _unified_mode(declaration)
    modes = {_mode_for_category(declaration, category) for category in ("goods", "services")} - {None}
    return next(iter(modes)) if len(modes) == 1 else "review"


def _unified_mode(declaration: Return) -> SmallMode:
    values = declaration.amounts
    gross, relief, due = (values[key] for key in ("vat_small_unified_gross", "vat_small_unified_relief", "vat_due"))
    sales = values["vat_small_total_sales"]
    if sales <= 0 or min(gross, relief, due) < 0 or any(
        values.get(key) for key in ("vat_unified_refund_project", "vat_small_threshold_unverified")
    ):
        return "review"
    threshold_sales = values.get(VAT_SMALL_THRESHOLD_SALES)
    if threshold_sales:
        if sales == threshold_sales and sales < THRESHOLD[declaration.period[4]] and gross == relief == due == 0:
            return "exempt"
        return "review"
    if relief == 0:
        for mode, rate in (("reduced", REDUCED_RATE), ("full", NORMAL_RATE)):
            expected = money(sales * rate)
            if max(abs(gross - expected), abs(due - expected)) <= ROUNDING_TOLERANCE:
                return mode
    return "review"


def small_history_mode(returns: list[Return]) -> SmallMode:
    modes = {_mode_for_return(item) for item in returns}
    return next(iter(modes)) if len(modes) == 1 else "review"


def forecast_small(
    mode: SmallMode, period: str, sales: tuple[Decimal, Decimal], *, unified: bool = False,
) -> tuple[tuple[SmallAmounts, SmallAmounts] | None, str]:
    if mode == "review":
        return None, "历史同时出现不同计税口径或存在尚未建模的业务，需复核本期票据和税费申报资料。"
    if not POLICY_FIRST_YEAR <= int(period[:4]) <= POLICY_LAST_YEAR:
        return None, "本期超出已配置的小规模优惠政策期间，需重新核对适用口径。"
    if min(sales) < 0:
        return None, "本期存在负销售额或冲减，需核对原交易所属期和发票。"
    below = sum(sales) < THRESHOLD[period[4]]
    if below != (mode == "exempt"):
        return None, "本期销售额达到或跌破起征点，需结合发票及免税资格复核后补填税额。"
    if unified and mode == "reduced":
        return (_unified_reduced(sales[0]), _unified_reduced(sales[1])), ""
    return (_amounts(mode, sales[0]), _amounts(mode, sales[1])), ""


def policy_explanation(mode: SmallMode) -> str:
    descriptions = {
        "reduced": "按历史验证的 3% 计税、减按 1% 的口径测算。须核对本期适用条件和发票。",
        "full": "按历史验证的 3% 计税口径测算。须核对本期适用条件和发票。",
        "exempt": "按历史验证的小微企业未达起征点口径测算。须核对本期发票和免税资格。",
        "review": "目前缺少可连续验证的计税口径。",
    }
    return descriptions[mode]
