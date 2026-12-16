"""Bind cached financial inputs to a taxpayer without storing the original identifier."""

import json
import re

from .taxpayer import FINGERPRINT_PATTERN


class CacheTaxpayerMismatch(ValueError):
    """The financial cache cannot be attributed to the current enterprise."""


def unpack_cache(document: object, taxpayer: str | None, kind: str) -> object:
    if isinstance(document, dict) and "cache_kind" in document:
        fingerprint = document.get("taxpayer")
        if (document.keys() != {"cache_kind", "taxpayer", "data"} or document["cache_kind"] != kind
                or not isinstance(fingerprint, str) or not re.fullmatch(FINGERPRINT_PATTERN, fingerprint)):
            raise ValueError(f"{kind}缓存结构无效。")
        if fingerprint != taxpayer:
            raise CacheTaxpayerMismatch(f"{kind}缓存的企业指纹不匹配，请使用当前企业的独立缓存文件。")
        return document["data"]
    if taxpayer is not None:
        raise CacheTaxpayerMismatch(f"旧{kind}缓存缺少企业指纹，请为当前企业使用新的缓存文件。")
    return document


def pack_cache(data: object, taxpayer: str | None, kind: str) -> bytes:
    document = data if taxpayer is None else {"cache_kind": kind, "taxpayer": taxpayer, "data": data}
    return json.dumps(document, ensure_ascii=False, default=str).encode("utf-8")
