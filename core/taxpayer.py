"""Compare taxpayer identifiers and extract the current report's filing header."""

from collections.abc import Iterable
from dataclasses import dataclass
from hashlib import sha256
import re

from .periods import clean

TAXPAYER_COLUMN = "纳税人识别号"
TAXPAYER_ALIASES = ("统一社会信用代码", "纳税人识别号(统一社会信用代码)")
TAXPAYER_NAME_COLUMN = "纳税人名称"
TAXPAYER_NAME_ALIASES = ("纳税人名称(公章)", "编制单位", "企业名称", "报表单位")
FINGERPRINT_PATTERN = r"[0-9a-f]{64}"
TAXPAYER_PATTERN = r"[A-Z0-9]{15,20}"
LABEL = r"(?:纳税人识别号(?:\s*\(\s*统一社会信用代码\s*\))?|统一社会信用代码)"
HEADER = re.compile(rf"^{LABEL}\s*:\s*"
                    r"([A-Z0-9]{15,20})(?![A-Z0-9])", re.IGNORECASE)
STANDALONE_HEADER = re.compile(rf"{LABEL}\s*:?")
_NAME_LABEL = "|".join(re.escape(label) for label in (*TAXPAYER_NAME_ALIASES, TAXPAYER_NAME_COLUMN))
_NEXT_LABEL = rf"{LABEL}|报告期|报表期间|报表所属期|所属期间|税款所属期|会计期间|金额单位|币别|币种"
_NAME_HEADER = re.compile(rf"^(?:{_NAME_LABEL})\s*:\s*(.*?)(?=\s*(?:{_NEXT_LABEL})\s*:|$)")
MAX_TAXPAYER_NAME = 160


def normalize_taxpayer_number(value: object) -> str | None:
    normalized = clean(value).upper()
    if not normalized:
        return None
    if not isinstance(value, str) or not re.fullmatch(TAXPAYER_PATTERN, normalized):
        raise ValueError("纳税人识别号须保留为完整文本。脱敏文件可留空。")
    return normalized


def taxpayer_fingerprint(value: object) -> str | None:
    number = normalize_taxpayer_number(value)
    return sha256(number.encode("ascii")).hexdigest() if number else None


@dataclass(frozen=True, repr=False)
class TaxpayerIdentity:
    number: str
    name: str | None = None

    @property
    def fingerprint(self) -> str:
        return sha256(self.number.encode("ascii")).hexdigest()


def filing_identity(numbers: Iterable[object], names: Iterable[object]) -> TaxpayerIdentity | None:
    identifiers = {number for value in numbers if (number := normalize_taxpayer_number(value))}
    if len(identifiers) > 1:
        same_taxpayer(taxpayer_fingerprint(number) for number in identifiers)
    if not identifiers:
        return None
    labels = {label for value in names if isinstance(value, str) and (label := clean(value))
              and len(label) <= MAX_TAXPAYER_NAME and label.isprintable()}
    return TaxpayerIdentity(next(iter(identifiers)), next(iter(labels)) if len(labels) == 1 else None)


def same_taxpayer(fingerprints: Iterable[str | None]) -> str | None:
    known = {fingerprint for fingerprint in fingerprints if fingerprint is not None}
    if len(known) > 1:
        raise ValueError("纳税人识别号不一致，请确认账表、申报表和企业规则属于同一家企业。")
    return next(iter(known), None)


def _header_numbers(rows: Iterable[Iterable[object]]) -> Iterable[object]:
    for row in rows:
        cells = tuple(row)
        for index, cell in enumerate(cells):
            text = clean(cell)
            if match := HEADER.match(text):
                yield match[1]
            elif STANDALONE_HEADER.fullmatch(text):
                # Merged title cells leave empty positions before the identifier.
                following = next((value for value in cells[index + 1:] if clean(value)), None)
                if re.fullmatch(TAXPAYER_PATTERN, clean(following).upper()):
                    yield following


def header_taxpayer(rows: Iterable[Iterable[object]]) -> str | None:
    return same_taxpayer(taxpayer_fingerprint(value) for value in _header_numbers(rows))


def header_taxpayer_identity(rows: list[list | tuple]) -> TaxpayerIdentity | None:
    names = []
    for row in rows:
        for index, cell in enumerate(row):
            text = clean(cell)
            if (match := _NAME_HEADER.match(text)) and match[1]:
                names.append(match[1])
            elif re.fullmatch(rf"(?:{_NAME_LABEL})\s*:?", text) and index + 1 < len(row):
                names.append(row[index + 1])
    return filing_identity(_header_numbers(rows), names)
