"""Normalize explicitly dated monthly and quarterly reporting periods."""

from calendar import monthrange
from datetime import date, datetime
import re
from unicodedata import normalize

PERIOD_LABELS = ("报告期", "报表期间", "会计期间", "会计月份", "申报期间", "所属期间", "税款所属期",
                 "税款所属时间", "所属期")
ACCOUNT_YEAR = "会计年度"
QUARTER = re.compile(
    r"(?<!\d)([1-9]\d{3})(?:[-_. ]?q([1-4])|年?第?([一二三四1-4])季度)(?!\d)",
    re.IGNORECASE,
)
_MONTH_VALUE = r"(?:[-_.\s]?m\d{1,2}|年(?:第)?\d{1,2}[月期]|-\d{2})"
_MONTH_TOKEN = rf"(?<!\d)([1-9]\d{{3}})({_MONTH_VALUE})(?!\d)"
MONTH = re.compile(_MONTH_TOKEN, re.IGNORECASE)
MONTH_RANGE = re.compile(rf"{_MONTH_TOKEN}(?:至|到|~|—|–|-)(?:{_MONTH_TOKEN}|(第?\d{{1,2}}[月期])(?!\d))",
                         re.IGNORECASE)
DATE_TOKEN = r"([1-9]\d{3})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:00:00:00)?(?!\d)"
DATE_RANGE = re.compile(rf"{DATE_TOKEN}(?:至|到|~|—|–|-){DATE_TOKEN}")
YEAR_NUMBER = re.compile(r"([1-9]\d{3})(?:年|\.0+)?")
MONTH_NUMBER = re.compile(r"第?(\d{1,2})(?:月|期|\.0+)?")
COMPACT_MONTH = re.compile(r"([1-9][0-9]{3})([0-9]{2})(?:\.0+)?")
SEPARATED_MONTH = re.compile(r"([1-9][0-9]{3})\s*[./-]\s*([0-9]{1,2})")
PERIOD_HEADER = re.compile(r"(?:" + "|".join((*PERIOD_LABELS, "期间")) + r")\s*[:=]?\s*(.*)$")
CHINESE_QUARTERS = {value: str(index) for index, value in enumerate("一二三四", 1)}
MONTHS_PER_QUARTER = 3


def period_dates(period: str) -> tuple[date, date]:
    year, part = int(period[:4]), int(period[5:])
    end_month = part if period[4] == "M" else part * MONTHS_PER_QUARTER
    start_month = end_month if period[4] == "M" else end_month - MONTHS_PER_QUARTER + 1
    return date(year, start_month, 1), date(year, end_month, monthrange(year, end_month)[1])


def open_quarter_months(last_period: str) -> tuple[tuple[str, ...], str | None]:
    """Return the elapsed months of an open quarter and its same-year predecessor."""
    if last_period[4] != "M":
        return (), None
    last_month = int(last_period[5:])
    elapsed = last_month % MONTHS_PER_QUARTER
    if not elapsed:
        return (), None
    previous = last_month - elapsed
    year = last_period[:4]
    return (tuple(f"{year}M{month:02d}" for month in range(previous + 1, last_month + 1)),
            f"{year}M{previous:02d}" if previous else None)


def clean(value: object) -> str:
    return normalize("NFKC", str(value)).strip() if value is not None else ""


def period_for_dates(start: date, end: date) -> str:
    if start.day != 1 or start.year != end.year or end.day != monthrange(end.year, end.month)[1]:
        raise ValueError("日期范围须覆盖完整自然月或自然季度。")
    if start.month == end.month:
        return f"{start.year}M{start.month:02d}"
    if start.month % 3 == 1 and end.month == start.month + 2:
        return f"{start.year}Q{(start.month - 1) // 3 + 1}"
    raise ValueError("日期范围须覆盖完整自然月或自然季度。")


def parse_date(value: object) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = re.sub(r"\s", "", clean(value))
    match = re.fullmatch(DATE_TOKEN, text)
    if match is None:
        raise ValueError("日期须明确到日。")
    return date(*(int(part) for part in match.groups()))


def _calendar_month(value: str) -> int:
    month = int(re.search(r"\d+", value)[0])
    if not 1 <= month <= 12:
        raise ValueError("期间月份必须在 1 至 12 之间。")
    return month


def explicit_month(value: object) -> str | None:
    text = clean(value)
    match = COMPACT_MONTH.fullmatch(text)
    if match is None and isinstance(value, str):
        match = SEPARATED_MONTH.fullmatch(text)
    return f"{match[1]}M{_calendar_month(match[2]):02d}" if match is not None else None


def explicit_header_months(values: list | tuple) -> set[str]:
    periods = set()
    for index, value in enumerate(values):
        if label := PERIOD_HEADER.search(clean(value)):
            raw_period = label[1] or next((item for item in values[index + 1:] if clean(item)), None)
            if period := explicit_month(raw_period):
                periods.add(period)
    return periods


def _month_range_period(match: re.Match) -> str:
    start_year, start, end_year, end, short_end = match.groups()
    first = _calendar_month(start)
    last = _calendar_month(end or short_end)
    begin, finish = int(start_year), int(end_year or start_year)
    return period_for_dates(date(begin, first, 1), date(finish, last, monthrange(finish, last)[1]))


def period_labels(value: object) -> set[str]:
    text = re.sub(r"\s*([:/~—–-])\s*", r"\1", clean(value))
    text = re.sub(r"(?<=[\d年月日期第])\s+(?=[\d年月日期第]|至|到)|(?<=[至到])\s+(?=[\d第])", "", text)
    periods = {f"{match[1]}Q{match[2] or CHINESE_QUARTERS.get(match[3], match[3])}"
               for match in QUARTER.finditer(text)}
    # Strip complete dates first so month tokens inside date ranges cannot create conflicts.
    for match in DATE_RANGE.finditer(text):
        start = date(*(int(item) for item in match.groups()[:3]))
        end = date(*(int(item) for item in match.groups()[3:]))
        periods.add(period_for_dates(start, end))
    standalone = re.sub(DATE_TOKEN, "", DATE_RANGE.sub("", text))
    periods.update(_month_range_period(match) for match in MONTH_RANGE.finditer(standalone))
    standalone = MONTH_RANGE.sub("", standalone)
    periods.update(f"{match[1]}M{_calendar_month(match[2]):02d}" for match in MONTH.finditer(standalone))
    return periods


def period_from_header(values: list | tuple) -> set[str]:
    for index, value in enumerate(values):
        if any(label in clean(value) for label in ("期间", *PERIOD_LABELS)):
            return period_labels(" ".join(clean(cell) for cell in values[index:])) | explicit_header_months(values)
    return set()


def row_period(value: object, context: set[str], *, year: object = None) -> str:
    periods = period_labels(value)
    if period := explicit_month(value):
        periods.add(period)
    if clean(year):
        year_match = YEAR_NUMBER.fullmatch(clean(year))
        if year_match is None:
            raise ValueError("会计年度须为四位年份。")
        if month := MONTH_NUMBER.fullmatch(clean(value)):
            periods.add(f"{year_match[1]}M{_calendar_month(month[1]):02d}")
        if any(period[:4] != year_match[1] for period in periods | context):
            raise ValueError("会计年度与所属期冲突。")
    if clean(value) and not periods:
        raise ValueError("期间须为可识别的月份、季度或完整日期范围。")
    combined = periods | context
    if len(combined) != 1:
        raise ValueError("期间缺失或冲突。请保留表内所属期，或在文件名中注明 YYYYQn / YYYYMnn。")
    return next(iter(combined))
