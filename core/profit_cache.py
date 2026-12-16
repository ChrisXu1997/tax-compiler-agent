"""Persist bounded monthly and quarterly profit amounts for next-period inputs."""

import json
from pathlib import Path
import re

from filelock import FileLock, Timeout

from .data_io import atomic_write, read_path
from .financial_cache import pack_cache, unpack_cache
from .filing_workflow import Rules
from .schema import PERIOD_PATTERN, PROFIT_REVENUE, PROFIT_REVENUE_LABEL, PROFIT_SOURCE, Account, Ledger, parse_amount
from .taxpayer import same_taxpayer

RETENTION = 6
LOCK_TIMEOUT = 5
CACHE_KIND = "利润表"


def _read_profit(path: Path, taxpayer: str | None) -> dict[str, Ledger]:
    try:
        document = json.loads(read_path(path))
    except FileNotFoundError:
        return {}
    except (ValueError, RecursionError) as exc:
        raise ValueError("无法读取企业利润表缓存。") from exc
    document = unpack_cache(document, taxpayer, CACHE_KIND)
    if not isinstance(document, dict) or len(document) > RETENTION * 2:
        raise ValueError("企业利润表缓存结构无效。")
    result = {}
    for period, row in document.items():
        if not (re.fullmatch(PERIOD_PATTERN, period) and isinstance(row, list) and len(row) == 2
                and isinstance(row[1], bool)):
            raise ValueError("企业利润表缓存有无效的期间或累计口径。")
        account = Account(PROFIT_REVENUE, PROFIT_REVENUE_LABEL, parse_amount(0), parse_amount(row[0]))
        result[period] = Ledger(period, {account.code: account}, source_kind=PROFIT_SOURCE, cumulative=row[1])
    return result


def load_profit(path: Path, *, taxpayer: str | None = None) -> tuple[Ledger, ...]:
    return tuple(_read_profit(path, taxpayer).values())


def remember_profit(path: Path, ledgers: list[Ledger], rules: Rules, *, taxpayer: str | None = None) -> tuple[Ledger, ...]:
    if not any(rule.ledger_source == PROFIT_SOURCE for rule in rules):
        return ()
    incoming = {ledger.period: ledger for ledger in ledgers if ledger.source_kind == PROFIT_SOURCE}
    if not incoming:
        return ()
    taxpayer = same_taxpayer((taxpayer, *(item.taxpayer for item in (*ledgers, *rules))))
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with FileLock(path.with_name(f"{path.name}.lock"), timeout=LOCK_TIMEOUT):
            previous = _read_profit(path, taxpayer)
            records = previous | incoming
            retained = [period for cadence in ("M", "Q")
                        for period in sorted(key for key in records if key[4] == cadence)[-RETENTION:]]
            contents = {key: [str(records[key].revenue()), records[key].cumulative] for key in retained}
            atomic_write(path, pack_cache(contents, taxpayer, CACHE_KIND))
    except Timeout as exc:
        raise ValueError("另一个会话正在保存企业利润表缓存，请稍后重试。") from exc
    return tuple(previous.values())
