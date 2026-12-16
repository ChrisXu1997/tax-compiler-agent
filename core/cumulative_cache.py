"""Keep recent cumulative account movements for the next local filing."""

import json
from dataclasses import replace
from decimal import Decimal
from pathlib import Path

from filelock import FileLock, Timeout
from pydantic import TypeAdapter, ValidationError

from .cumulative_ledgers import is_cumulative_ledger
from .data_io import MAX_FILE_BYTES, atomic_write, read_path
from .financial_cache import pack_cache, unpack_cache
from .schema import LEDGER_SOURCE, Ledger, LedgerSnapshot, MonthlySnapshot, ledger_from_snapshot, ledger_snapshot
from .taxpayer import same_taxpayer

RETENTION_PER_CADENCE = 6
LOCK_TIMEOUT_SECONDS = 5
SNAPSHOTS = TypeAdapter(dict[str, LedgerSnapshot | MonthlySnapshot])
CACHE_KIND = "累计余额表"


def _read_snapshots(path: Path, taxpayer: str | None) -> dict[str, Ledger]:
    try:
        document = json.loads(read_path(path), parse_float=Decimal)
    except FileNotFoundError:
        return {}
    except (ValueError, RecursionError) as exc:
        raise ValueError("本地累计余额表缓存格式无效。") from exc
    try:
        snapshots = SNAPSHOTS.validate_python(unpack_cache(document, taxpayer, CACHE_KIND))
    except ValidationError as exc:
        raise ValueError("本地累计余额表缓存格式无效。") from exc
    if len(snapshots) > RETENTION_PER_CADENCE * 2:
        raise ValueError("本地累计余额表缓存的期间数超过上限。")
    result = {}
    for period, item in snapshots.items():
        if isinstance(item, MonthlySnapshot):
            if not item.cumulative or period[5:] not in {"01", "1"}:
                raise ValueError("累计余额表缓存的期初留抵口径无效。")
            result[period] = item.restore(period)
        else:
            result[period] = ledger_from_snapshot(period, item)
    return result


def _snapshot(ledger: Ledger) -> LedgerSnapshot | dict:
    if ledger.opening_balances:
        return MonthlySnapshot.capture(ledger).model_dump(mode="json")
    return ledger_snapshot(ledger)


def load_cumulative(path: Path, *, taxpayer: str | None = None) -> tuple[Ledger, ...]:
    return tuple(_read_snapshots(path, taxpayer).values())


def remember_cumulative(path: Path, ledgers: list[Ledger], *, taxpayer: str | None = None) -> tuple[Ledger, ...]:
    taxpayer = same_taxpayer((taxpayer, *(ledger.taxpayer for ledger in ledgers)))
    incoming = {item.period: item if int(item.period[5:]) == 1 else replace(item, opening_balances={})
                for item in ledgers if is_cumulative_ledger(item)}
    replaced = {ledger.period for ledger in ledgers if ledger.source_kind == LEDGER_SOURCE and not ledger.cumulative}
    if not incoming and not replaced:
        return load_cumulative(path, taxpayer=taxpayer)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with FileLock(path.with_name(f"{path.name}.lock"), timeout=LOCK_TIMEOUT_SECONDS):
            stored = _read_snapshots(path, taxpayer)
            previous = {period: ledger for period, ledger in stored.items() if period not in replaced}
            combined = previous | incoming
            if combined == stored:
                return tuple(previous.values())
            retained = [period for cadence in ("M", "Q")
                        for period in sorted(key for key in combined if key[4] == cadence)[-RETENTION_PER_CADENCE:]]
            content = pack_cache({period: _snapshot(combined[period]) for period in retained}, taxpayer, CACHE_KIND)
            if len(content) > MAX_FILE_BYTES:
                raise ValueError("累计余额表缓存超过容量，请同时上传相邻两期账表。")
            atomic_write(path, content)
    except Timeout as exc:
        raise ValueError("当前企业的累计余额表缓存正在保存，请稍后重试。") from exc
    return tuple(previous.values())
