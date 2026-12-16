"""Convert cumulative profit reports into single-period revenue inputs."""

from dataclasses import replace
from decimal import Decimal

from .schema import PROFIT_REVENUE, PROFIT_SOURCE, Ledger


def profit_snapshots(ledgers: list[Ledger]) -> dict[str, Decimal]:
    return {ledger.period: ledger.revenue() for ledger in ledgers
            if ledger.source_kind == PROFIT_SOURCE and ledger.cumulative}


def prepare_profit_inputs(
    ledgers: list[Ledger], previous: dict[str, Decimal],
) -> tuple[list[Ledger], dict[str, str]]:
    known = previous | profit_snapshots(ledgers)
    pending = {}
    result = []
    for ledger in ledgers:
        if not ledger.cumulative or ledger.source_kind != PROFIT_SOURCE:
            result.append(ledger)
            continue
        period = ledger.period
        step = int(period[5:])
        sources = (period,)
        value = ledger.revenue()
        if step > 1:
            offset = f"{step - 1:02d}" if period[4] == "M" else str(step - 1)
            prior = period[:5] + offset
            if prior not in known:
                pending[period] = f"{period} 为年初累计利润表，差分需要上期累计利润表 {prior}。"
                continue
            sources = (prior, period)
            value -= known[prior]
        account = replace(ledger.accounts[PROFIT_REVENUE], credit=value)
        result.append(replace(ledger, accounts={PROFIT_REVENUE: account}, cumulative=False, source_periods=sources))
    return result, pending
