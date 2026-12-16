"""Recognize current-period and year-to-date revenue in profit statements."""

from calendar import monthrange
from datetime import date
import re

from .ledger_money import AMOUNT_UNIT, BASE_CURRENCY, CURRENCY, money_header, reporting_yuan_shift
from .periods import DATE_RANGE, MONTHS_PER_QUARTER, clean, explicit_header_months, period_for_dates, period_labels, row_period
from .schema import PROFIT_REVENUE, PROFIT_REVENUE_LABEL, parse_amount
from .taxpayer import header_taxpayer_identity

TITLE = re.compile(r"利润表|损益表")
CONSOLIDATED_TITLE = re.compile(
    r"(?:^|[·:《])(?:(?:集团)?合并(?:利润表|损益表)|"
    r"(?:利润表|损益表)(?:\((?:集团)?合并(?:口径)?\)|[-_—·](?:集团)?合并(?:口径)?))"
    r"(?=$|[》(_—\-·]|\d)"
)
CONSOLIDATED_SCOPE = re.compile(r"(?:报表(?:范围|口径|类型)|编制口径):?(?:集团)?合并(?:口径|报表)?")
MONTHLY_CURRENT = {"本月金额", "本月数"}
QUARTERLY_CURRENT = {"本季金额", "本季数", "本季度金额"}
CURRENT = MONTHLY_CURRENT | QUARTERLY_CURRENT | {"本期发生额", "当期发生额"}
CUMULATIVE = {"本年累计金额", "本年累计数", "本年累计", "年初至本期末金额"}
CONTEXTUAL = {"本期金额", "本期数"}
COMPARATIVE = {"上期金额", "上期数", "上年同期金额", "上年同期数"}
REVENUE_LABELS = {"营业收入", "经营收入"}
ITEM_HEADER = {"项目", "项目名称", "报表项目"}
AMOUNT_HEADERS = CURRENT | CUMULATIVE | CONTEXTUAL | COMPARATIVE
REPORT_RANGES = re.compile(r"(?<!\d)(\d{4})年?[1１][月.\-—至到~]+(\d{1,2})月")


def _heading(value: object) -> str:
    return re.sub(r"\s", "", clean(value))


def profit_sheet(title: str, rows: list[tuple]) -> bool:
    return bool(TITLE.search(title) or any(TITLE.search(_heading(value))
                                          for row in rows[:5] for value in row))


def profit_table(rows: list[tuple]) -> bool:
    for row in rows:
        labels = {_heading(value) for value in row}
        if ITEM_HEADER & labels and AMOUNT_HEADERS & labels:
            return True
    return False


def consolidated_profit(title: str, rows: list[tuple]) -> bool:
    headings = [_heading(title)]
    scopes = []
    for row in rows:
        labels = [_heading(value) for value in row]
        if ITEM_HEADER.intersection(labels) and AMOUNT_HEADERS.intersection(labels):
            break
        headings.extend(labels)
        scopes.append("".join(labels))
    return any(CONSOLIDATED_TITLE.search(heading) for heading in headings) or (
        any(TITLE.search(heading) for heading in headings)
        and any(CONSOLIDATED_SCOPE.fullmatch(scope) for scope in (*headings, *scopes))
    )


def _report_period(values: list[str], inherited: set[str], amount_header: str) -> str:
    evidence = set(inherited)
    endpoints = set()
    for value in values:
        for match in DATE_RANGE.finditer(value):
            start = date(*(int(item) for item in match.groups()[:3]))
            end = date(*(int(item) for item in match.groups()[3:]))
            if start == date(end.year, 1, 1) and end.day == monthrange(end.year, end.month)[1]:
                endpoints.add((end.year, end.month))
            else:
                evidence.add(period_for_dates(start, end))
        trimmed = DATE_RANGE.sub("", value)
        endpoints.update((int(match[1]), int(match[2])) for match in REPORT_RANGES.finditer(trimmed))
        evidence.update(period_labels(REPORT_RANGES.sub("", trimmed)))
    frequency = None
    if amount_header in MONTHLY_CURRENT:
        frequency = "M"
    elif amount_header in QUARTERLY_CURRENT:
        frequency = "Q"
    if not evidence and frequency and len(endpoints) == 1:
        year, month = next(iter(endpoints))
        if not 1 <= month <= 12:
            raise ValueError("利润表表头日期的月份必须在 1 至 12 之间。")
        if frequency == "M":
            evidence.add(f"{year}M{month:02d}")
        elif month % MONTHS_PER_QUARTER == 0:
            evidence.add(f"{year}Q{month // MONTHS_PER_QUARTER}")
        else:
            raise ValueError("利润表金额列标明本季，但表头日期未到季度末。")
    period = row_period(None, evidence)
    if frequency and period[4] != frequency:
        raise ValueError("利润表金额列与所属期的月度或季度口径不一致。")
    month = int(period[5:]) * (MONTHS_PER_QUARTER if period[4] == "Q" else 1)
    if endpoints and endpoints != {(int(period[:4]), month)}:
        raise ValueError("利润表表头日期和所属期不一致。")
    return period


def _locate(rows: list[tuple]) -> tuple[int, int, int, bool]:
    for index, row in enumerate(rows):
        labels = [_heading(value) for value in row]
        if not ITEM_HEADER.intersection(labels):
            continue
        items = [i for i, name in enumerate(labels) if name in ITEM_HEADER]
        available = set(labels)
        if CUMULATIVE & available:
            # On the small-enterprise format the cumulative column names the distinction.
            groups = ((CURRENT | CONTEXTUAL, False), (CUMULATIVE, True))
        elif COMPARATIVE & available:
            groups = ((CURRENT, False), (CONTEXTUAL, True))
        else:
            groups = ((CURRENT, False),)
        for candidates, cumulative in groups:
            amounts = [i for i, name in enumerate(labels) if name in candidates]
            if not amounts:
                continue
            if len(items) != 1 or len(amounts) != 1:
                raise ValueError("利润表有多个项目或金额候选列，无法确认当期取值。")
            return index, items[0], amounts[0], cumulative
    raise ValueError("无法识别利润表发生额。请保留当期和累计列名，或使用明确的本月、本季发生额列。")


def read_profit(rows: list[tuple], inherited: set[str]) -> dict:
    header, item, amount, cumulative = _locate(rows)
    header_rows = rows[:header]
    if consolidated_profit("", header_rows):
        raise ValueError("合并利润表仅供参考，请上传申报主体的单体利润表或科目余额表。")
    front = [_heading(value) for row in header_rows for value in row]
    declarations = money_header(header_rows)
    shift = reporting_yuan_shift(declarations.get(BASE_CURRENCY, ()), declarations.get(CURRENCY, ()),
                                 declarations.get(AMOUNT_UNIT, ()), report="利润表")
    explicit = set().union(*(explicit_header_months(row) for row in header_rows))
    period = _report_period(front, inherited | explicit, _heading(rows[header][amount]))
    revenues = []
    for row in rows[header + 1:]:
        label = re.sub(r"^(?:[一二三四五六七八九十]+[、.]|加[:：])", "", _heading(row[item]))
        if label in REVENUE_LABELS:
            revenues.append(row[amount])
    if len(revenues) != 1 or not clean(revenues[0]):
        raise ValueError("利润表须有一条明确、已填金额的营业收入或经营收入。")
    revenue = parse_amount(revenues[0], decimal_shift=shift)
    identity = header_taxpayer_identity(header_rows)
    return {"期间": period, "科目编码": PROFIT_REVENUE, "科目名称": PROFIT_REVENUE_LABEL,
            "本期借方发生额": 0, "本期贷方发生额": revenue, "_profit": True, "_cumulative": cumulative,
            "_taxpayer": identity.fingerprint if identity else None, "_taxpayer_identity": identity}
