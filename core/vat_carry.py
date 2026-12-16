"""Verify general VAT carryover on contiguous filed returns."""

from decimal import Decimal
import re

from .schema import HistoricalCheck, Ledger, Return, VAT_INPUT_TRANSFER, VATOpeningEvidence, account_ref

VAT_CARRY_KEYS = {
    "output": "vat_carry_output",
    "input": "vat_current_input",
    "opening": "vat_carry_opening",
    "closing": "vat_carry_closing",
}
VERIFIED_ADJUSTMENTS = {
    "vat_main_row_13", "vat_main_row_20", "vat_main_input_adjustment",
    "vat_unified_0b03", "vat_unified_0b08", "vat_unified_input_adjustment",
}
UNSUPPORTED_ADJUSTMENTS = {
    *(f"vat_main_row_{n}" for n in (5, 7, 8, 14, 15, 16, 21, 22, 23)),
    *(f"vat_unified_{key}" for key in ("0b04", "0b09", "0b10", "0b11")),
    "vat_main_due_adjustment", "vat_main_refund_project", "vat_unified_refund_project",
}
_VAT_ADJUSTMENT_ACCOUNT = re.compile(
    r"进项税额转出|加计抵减|简易计税|应纳税额减征|即征即退|免抵退|出口退税|留抵退税|纳税检查调整"
)


def current_vat_adjustment_codes(ledger: Ledger, *, transfer_ref: str | None = None) -> tuple[str, ...]:
    return tuple(sorted(account.code for account in ledger.accounts.values()
                        if account.code.startswith("2221") and (account.debit or account.credit)
                        and (account_ref(account.code, "credit") != transfer_ref or account.debit)
                        and _VAT_ADJUSTMENT_ACCOUNT.search(account.name)))


def tax_refs_with_opposite_activity(ledger: Ledger) -> set[str]:
    return {account_ref(account.code, side) for account in ledger.accounts.values() if account.code.startswith("2221")
            for side, opposite in (("debit", "credit"), ("credit", "debit")) if getattr(account, opposite)}


def prepayment_activity(ledger: Ledger) -> tuple[str, ...]:
    return tuple(sorted(account.code for account in ledger.accounts.values() if account.code.startswith("2221")
                        and (account.debit or account.credit) and re.search(r"预缴|预交", account.name)))


def vat_input_activity(ledger: Ledger) -> tuple[str, ...]:
    return tuple(sorted(account.code for account in ledger.accounts.values() if account.code.startswith("2221")
                        and (account.debit or account.credit) and "进项税" in account.name))


def is_vat_input_total(code: str, name: str) -> bool:
    return code.startswith("2221") and name.endswith("进项税额") and not re.search(
        r"待认证|待抵扣|待转|即征即退|转出|退税|出口|查补|专票|发票|农产品", name,
    )


def prior_period(period: str) -> str:
    number = int(period[5:]) - 1
    cadence = period[4]
    year = int(period[:4])
    if number == 0:
        year -= 1
        number = 12 if cadence == "M" else 4
    return f"{year}{cadence}{number:02d}" if cadence == "M" else f"{year}{cadence}{number}"


def verified_closing(returns: list[Return], *, input_transfer: bool = False) -> Decimal | None:
    """Return the last filed balance only after reconstructing the entire series."""
    previous: Return | None = None
    closing = None
    for entry in returns:
        values = entry.amounts
        keys = (*VAT_CARRY_KEYS.values(), "vat_input_tax", "vat_due")
        if not set(keys) <= values.keys() or any(values.get(key) for key in UNSUPPORTED_ADJUSTMENTS):
            return None
        output, gross_input, opening, closing, actual_input, due = (values[key] for key in keys)
        transfer = values.get(VAT_INPUT_TRANSFER.key)
        if input_transfer:
            if transfer is None or not 0 <= transfer <= gross_input + opening:
                return None
        elif transfer:
            return None
        if min(output, gross_input, opening, closing, actual_input, due) < 0:
            return None
        if (actual_input, due, closing) != carry_amounts(output, gross_input, opening, transfer or Decimal(0)):
            return None
        if previous is not None and (
            previous.period != prior_period(entry.period)
            or previous.amounts[VAT_CARRY_KEYS["closing"]] != opening
        ):
            return None
        previous = entry
    return closing


def find_opening_evidence(history: list[tuple[Ledger, Return]]) -> VATOpeningEvidence | None:
    """Learn only an explicit balance that agrees with filed values through changes."""
    expected = [entry.amounts[VAT_CARRY_KEYS["opening"]] for _, entry in history]
    if len(set(expected)) < 2:
        return None
    matches = [code for code in history[0][0].opening_balances if all(
        ledger.opening_balances.get(code) == value for (ledger, _), value in zip(history, expected)
    )]
    if len(matches) != 1:
        return None
    code, = matches
    if len({ledger.accounts[code].name for ledger, _ in history}) != 1:
        return None
    return VATOpeningEvidence(account=code, backtest=[
        HistoricalCheck(period=ledger.period, expected=value, calculated=ledger.opening_balances[code])
        for (ledger, _), value in zip(history, expected)
    ])


def carry_amounts(
    output: Decimal, current_input: Decimal, opening: Decimal, transfer: Decimal = Decimal(0),
) -> tuple[Decimal, Decimal, Decimal]:
    available = current_input + opening - transfer
    actual = min(output, available)
    return actual, output - actual, available - actual
