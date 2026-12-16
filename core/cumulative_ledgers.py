"""Normalize explicitly year-to-date account movements against adjacent snapshots."""

from dataclasses import replace

from .schema import LEDGER_SOURCE, Account, Ledger, LedgerSnapshot, ledger_snapshot
from .vat_carry import prior_period


def is_cumulative_ledger(ledger: Ledger) -> bool:
    return ledger.source_kind == LEDGER_SOURCE and ledger.cumulative


def latest_snapshots(ledgers: list[Ledger], sources: set[str]) -> dict[str, LedgerSnapshot]:
    latest = {}
    for ledger in sorted(ledgers, key=lambda item: item.period):
        if is_cumulative_ledger(ledger) and ledger.period in sources:
            latest[ledger.period[4]] = ledger
    return {ledger.period: ledger_snapshot(ledger) for ledger in latest.values()}


def prepare_cumulative_ledgers(
    ledgers: list[Ledger], previous: dict[str, Ledger],
) -> tuple[list[Ledger], dict[str, str]]:
    known = previous | {item.period: item for item in ledgers if is_cumulative_ledger(item)}
    prepared = []
    pending = {}
    for ledger in ledgers:
        if not is_cumulative_ledger(ledger):
            prepared.append(ledger)
            continue
        period = ledger.period
        if int(period[5:]) == 1:
            prepared.append(replace(ledger, cumulative=False, source_periods=(period,)))
            continue
        prior = prior_period(period)
        if prior not in known:
            pending[period] = f"{period} 需要上期累计余额表 {prior}，才能换算当期借贷发生额。"
            continue
        old = known[prior].accounts
        current = ledger.accounts
        changed = {code for code in old.keys() & current.keys() if old[code].name != current[code].name}
        removed = {code for code in old.keys() - current.keys() if old[code].debit or old[code].credit}
        if changed or removed:
            codes = "、".join(sorted(changed | removed)[:8])
            pending[period] = f"{period} 与 {prior} 的累计科目缺失或名称变化（{codes}），请补齐同口径账表。"
            continue
        accounts = {
            code: Account(code, account.name, account.debit - old[code].debit, account.credit - old[code].credit)
            if code in old else account for code, account in current.items()
        }
        prepared.append(replace(ledger, accounts=accounts, cumulative=False, source_periods=(prior, period),
                                opening_balances={}))
    return prepared, pending
