"""Keep recent normalized monthly inputs for local quarterly draft calculation."""

import json
from pathlib import Path

from filelock import FileLock, Timeout

from .data_io import LEDGER_COLUMNS, MAX_FILE_BYTES, atomic_write, parse_ledger, read_path
from .excel_import import OPENING_COLUMNS
from .financial_cache import pack_cache, unpack_cache
from .filing_workflow import MONTHS_PER_QUARTER, Rules, quarter_for_month
from .schema import LEDGER_SOURCE, Ledger
from .taxpayer import same_taxpayer

RETAIN_RECENT_MONTHS = 2 * MONTHS_PER_QUARTER
LOCK_TIMEOUT_SECONDS = 5
STORE_VERSION = 1
CACHE_KIND = "月度余额表"


def _read_months(path: Path, taxpayer: str | None) -> dict[str, Ledger]:
    try:
        document = json.loads(read_path(path))
    except FileNotFoundError:
        return {}
    except (ValueError, RecursionError) as exc:
        raise ValueError("无法读取企业的本地月度账表缓存。") from exc
    document = unpack_cache(document, taxpayer, CACHE_KIND)
    if (not isinstance(document, dict) or document.get("version") != STORE_VERSION
            or not isinstance(months := document.get("months"), list) or len(months) > RETAIN_RECENT_MONTHS):
        raise ValueError("企业月度账表缓存版本或结构无效。")
    result = {}
    for rows in months:
        ledger = parse_ledger("本地月度账表缓存.json", json.dumps(rows, ensure_ascii=False).encode("utf-8"))
        if ledger.period[4] != "M" or ledger.period in result:
            raise ValueError("企业月度账表缓存含无效或重复期间。")
        result[ledger.period] = ledger
    return result


def _month_records(ledger: Ledger) -> list[dict]:
    records = []
    for row in ledger.accounts.values():
        record = dict(zip(LEDGER_COLUMNS, (ledger.period, row.code, row.name, row.debit, row.credit)))
        if row.code in ledger.opening_balances:
            record.update(zip(OPENING_COLUMNS, (ledger.opening_balances[row.code], 0)))
        records.append(record)
    return records


def _quarter_cutoff(rules: Rules) -> str | None:
    return min((rule.periods[-1] for rule in rules
                if rule.periods[-1][4] == "Q" and rule.ledger_source == LEDGER_SOURCE), default=None)


def _eligible_months(path: Path, cutoff: str, taxpayer: str | None) -> dict[str, Ledger]:
    return {period: ledger for period, ledger in _read_months(path, taxpayer).items()
            if quarter_for_month(period) > cutoff}


def load_months(path: Path, rules: Rules, *, taxpayer: str | None = None) -> tuple[Ledger, ...]:
    cutoff = _quarter_cutoff(rules)
    taxpayer = same_taxpayer((taxpayer, *(rule.taxpayer for rule in rules)))
    return tuple(_eligible_months(path, cutoff, taxpayer).values()) if cutoff is not None else ()


def remember_months(path: Path, ledgers: list[Ledger], rules: Rules, *, taxpayer: str | None = None) -> tuple[Ledger, ...]:
    """Return previously saved months and atomically update the bounded cache."""
    cutoff = _quarter_cutoff(rules)
    if cutoff is None:
        return ()
    taxpayer = same_taxpayer((taxpayer, *(item.taxpayer for item in (*ledgers, *rules))))
    monthly = [ledger for ledger in ledgers if ledger.period[4] == "M" and ledger.source_kind == LEDGER_SOURCE
               and quarter_for_month(ledger.period) > cutoff]
    incoming = {ledger.period: ledger for ledger in monthly}
    if len(incoming) != len(monthly):
        raise ValueError("本次导入有重复的月度科目余额表。")
    if not incoming:
        return tuple(_eligible_months(path, cutoff, taxpayer).values())
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with FileLock(path.with_name(f"{path.name}.lock"), timeout=LOCK_TIMEOUT_SECONDS):
            previous = _eligible_months(path, cutoff, taxpayer)
            # An uploaded cumulative balance supersedes the old current-period copy.
            combined = {period: ledger for period, ledger in (previous | incoming).items() if not ledger.cumulative}
            if combined == previous:
                return tuple(previous.values())
            retained = sorted(combined)[-RETAIN_RECENT_MONTHS:]
            serialized = pack_cache({
                "version": STORE_VERSION,
                "months": [_month_records(combined[period]) for period in retained],
            }, taxpayer, CACHE_KIND)
            if len(serialized) > MAX_FILE_BYTES:
                raise ValueError("月度账表缓存超过容量，请直接上传同季三个月的账表或季度余额表。")
            atomic_write(path, serialized)
    except Timeout as exc:
        raise ValueError("当前企业的月度账表正在保存，请稍后重试。") from exc
    return tuple(previous.values())
