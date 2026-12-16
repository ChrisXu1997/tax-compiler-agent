"""Local advisory checks. No changes to rule amounts or official-form gates."""
from dataclasses import dataclass
from decimal import Decimal
from statistics import median

from .schema import LEDGER_SOURCE, REVENUE_PREFIXES, Ledger, Rule, account_ref, is_stamp_purchase_basis

HIGH = '高置信度'
CHECK = '需确认变动'
BLOCK = '异常/待补全'
SWING = Decimal('0.50')
NOTICE = '高置信度可自动填入草稿，需确认变动建议复核，异常/待补全请重点核查。未覆盖仅指本次规则未直接引用该科目发生额，不等于未申报。'


@dataclass(frozen=True)
class Finding:
    code: str
    message: str
    field: str | None = None
    account: str | None = None
    needs_review: bool = True


def compare_field(rule: Rule, label: str, current: Decimal) -> Finding | None:
    latest = rule.backtest[-1]
    previous = latest.expected
    typical = median(check.expected for check in rule.backtest)
    if current == 0 and previous:
        code, reason = 'FIELD_ZERO', '较最近历史期归零'
    elif not current and (last := next((c for c in reversed(rule.backtest) if c.expected), None)):
        code, reason = 'FIELD_ZERO', f'历史有发生额（{last.period} 为 {last.expected:,.2f} 元），本期为零'
    elif current * previous < 0:
        code, reason = 'FIELD_REVERSAL', '较最近历史期正负反转'
    elif current and not previous:
        code, reason = 'FIELD_FROM_ZERO', '最近历史期为零，本期出现发生额'
    elif any(base and abs(current - base) > abs(base) * SWING for base in (previous, typical)):
        code, reason = 'FIELD_SWING', f'较最近历史期或历史中位数波动超过 {SWING:.0%}'
    else:
        return None
    return Finding(code, f'{label}{reason}。{latest.period} 为 {previous:,.2f} 元，历史中位数 {typical:,.2f} 元，'
                         f'本期 {current:,.2f} 元。请核对业务变化和冲销。', field=rule.field)


def uncovered(ledger: Ledger, refs: set[str]):
    if ledger.source_kind != LEDGER_SOURCE:
        return
    for code, item in sorted(ledger.accounts.items()):
        if not (item.debit or item.credit) or any(account_ref(code, side) in refs for side in ('debit', 'credit')):
            continue
        # Keep routine settlement and expense accounts visible without escalating the whole draft.
        relevant = code.startswith((*REVENUE_PREFIXES, '2221')) or is_stamp_purchase_basis(code, item.name)
        missing = ledger.incomplete_accounts.get(code)
        scope = f'（缺 {"、".join(missing)}，仅列已知金额）' if missing else ''
        yield Finding('UNCOVERED_ACCOUNT', f'规则未覆盖科目 {code} {item.name}{scope}，借方 {item.debit:,.2f} 元、'
                      f'贷方 {item.credit:,.2f} 元。请核对适用范围。', account=code, needs_review=relevant)
