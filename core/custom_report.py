"""Locally computed custom tax drafts with optional semantic review of verified candidates."""
from collections.abc import Callable
import csv
from dataclasses import dataclass, replace
from decimal import Decimal
from io import BytesIO, StringIO
import re
from typing import TYPE_CHECKING

from openpyxl import Workbook
from openpyxl.cell import Cell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .data_io import MAX_FILE_BYTES, MAX_NAME
from .excel_import import MAX_ROWS
from .filing_workflow import _ledger_index, _matching_ledger, quarter_for_month
from .formula import rate_formula
from .periods import row_period
from .review_notes import IDENTIFIERS, ReviewNotes
from .rule_compiler import Decision
from .schema import (DUE_FIELDS, FORM_BY_KEY, FieldSpec, LEDGER_SOURCE, Ledger, MAX_HISTORY, MIN_HISTORY,
                     MONEY_LIMIT, PERIOD_PATTERN, account_ref, money, parse_amount)
from .taxpayer import TAXPAYER_COLUMN, same_taxpayer, taxpayer_fingerprint

if TYPE_CHECKING:
    from .discovery import Learned


_COLUMNS = ('期间', '税种', '栏位编码', '栏位名称', '申报金额')
# A series is specific to one tax and cadence. Missing amounts are never zero.
_PeriodRows = dict[str, dict[str, tuple[str, Decimal | None]]]


def _read(files: list[tuple[str, bytes]]) -> tuple[dict[tuple[str, str], _PeriodRows], str | None]:
    groups = {}
    fingerprint = None
    for name, data in files:
        if not name.lower().endswith('.tax.csv') or len(data) > MAX_FILE_BYTES:
            raise ValueError('自定义税表须为 .tax.csv 文件，每份不超过 10 MiB。')
        try:
            reader = csv.reader(StringIO(data.decode('utf-8-sig'), newline=''), strict=True)
            columns = tuple(s.strip() for s in next(reader, ()))
            if columns not in (_COLUMNS, _COLUMNS + (TAXPAYER_COLUMN,)):
                raise ValueError('自定义税表表头须依次为期间、税种、栏位编码、栏位名称、申报金额，可在末列加纳税人识别号。')
            found = False
            for row in reader:
                if not row:
                    continue
                if len(row) != len(columns):
                    raise ValueError(f'自定义税表第 {reader.line_num} 行列数与表头不一致。')
                date, tax, key, label, value, *identifier = [s.strip() for s in row]
                if not all(s and s.isprintable() and len(s) <= MAX_NAME for s in (tax, key, label)):
                    raise ValueError(f'自定义税表第 {reader.line_num} 行税种、栏位编码或名称无效。')
                if tax in DUE_FIELDS or key.lower() in FORM_BY_KEY:
                    raise ValueError('通用表与内置税种或栏位编码重名，请将标准税表导出为普通 CSV 或 Excel。')
                period = row_period(date, set())
                if not re.fullmatch(PERIOD_PATTERN, period):
                    raise ValueError('自定义税表须使用月度或季度期间。')
                if identifier:
                    fingerprint = same_taxpayer((fingerprint, taxpayer_fingerprint(identifier[0])))
                history = groups.setdefault((tax, period[4]), {})
                fields = history.setdefault(period, {})
                if key in fields:
                    raise ValueError(f'{period} 自定义税表 {tax} 栏位 {key} 重复或冲突。')
                if len(fields) >= MAX_ROWS:
                    raise ValueError(f'自定义税表每税种每期最多 {MAX_ROWS} 栏。')
                fields[key] = label, parse_amount(value) if value else None
                found = True
            if not found:
                raise ValueError('自定义税表没有数据行。')
        except (UnicodeDecodeError, csv.Error) as exc:
            raise ValueError('自定义税表须为 UTF-8 编码的有效 CSV。') from exc
    for tax, frequency in groups:
        if frequency == 'M' and (tax, 'Q') in groups:
            raise ValueError(f'自定义税表同一税种不能混合月报和季报。请核对“{tax}”的申报期间。')
    return groups, fingerprint


def custom_taxpayer(files: list[tuple[str, bytes]]) -> str | None:
    """Validate all custom inputs and return their common SHA-256 fingerprint, if known."""
    return _read(files)[1]


def merge_custom_history(saved: list[tuple[str, bytes]], incoming: list[tuple[str, bytes]]) -> tuple[
        list[tuple[str, bytes]], str | None]:
    """Merge validated files by tax, canonical period and field. Persist the fingerprint separately."""
    records = {}
    fingerprint = None
    for file in (*saved, *incoming):
        # Parsing separately preserves the duplicate check *inside* each original file.
        groups, identity = _read([file])
        fingerprint = same_taxpayer((fingerprint, identity))
        for (tax, _), history in groups.items():
            for period, fields in history.items():
                for key, field in fields.items():
                    address = tax, period, key
                    prior_label, prior_amount = records.setdefault(address, field)
                    label, amount = field
                    if label != prior_label or (None not in (prior_amount, amount) and prior_amount != amount):
                        raise ValueError(f'{period} 自定义税表 {tax} 栏位 {key} 的名称或申报金额冲突。')
                    if prior_amount is None:
                        records[address] = field

    stream = StringIO(newline='')
    writer = csv.writer(stream)

    def encode(row):
        stream.seek(0)
        stream.truncate()
        writer.writerow(row)
        return stream.getvalue().encode('utf-8')

    files = []
    header = encode(_COLUMNS)
    chunk = bytearray(header)
    for (tax, period, key), (label, amount) in sorted(records.items()):
        value = '' if amount is None else f'{amount or Decimal(0):.2f}'
        line = encode((period, tax, key, label, value))
        if len(header) + len(line) > MAX_FILE_BYTES:
            raise ValueError('自定义税表单行超过文件大小限制。')
        if len(chunk) + len(line) > MAX_FILE_BYTES:
            files.append((f'history_{len(files) + 1:04d}.tax.csv', bytes(chunk)))
            chunk = bytearray(header)
        chunk.extend(line)
    if records:
        files.append((f'history_{len(files) + 1:04d}.tax.csv', bytes(chunk)))
    # Disjoint files can collectively exceed the per-period field limit.
    if files:
        _read(files)
    return files, fingerprint


@dataclass(frozen=True)
class _Source:
    code: str
    name: str
    side: str
    amounts: tuple[Decimal, ...]

    @property
    def label(self):
        direction = '借方' if self.side == 'debit' else '贷方'
        return f'{self.code} {self.name} · {direction}发生额'


def _sources(books: list[Ledger]) -> list[_Source]:
    shared = set.intersection(*(book.accounts.keys() - book.incomplete_accounts.keys() for book in books))
    sources = []
    for code in sorted(shared):
        accounts = [book.accounts[code] for book in books]
        if len({a.name for a in accounts}) != 1:
            continue
        for side in ('debit', 'credit'):
            amounts = tuple(getattr(a, side) for a in accounts)
            if len(set(amounts)) >= 3:
                sources.append(_Source(code, accounts[0].name, side, amounts))
    return sources


def _rates(amounts: tuple[Decimal, ...], targets: tuple[Decimal, ...]) -> list[Decimal]:
    """Find the simplest positive rate up to 100%, using at most six decimals.

    Work in integer cents to intersect the exact ROUND_HALF_UP intervals.
    For absolute input x, output y and rate k / scale, a match requires
    (2*y-1)*scale <= 2*x*k < (2*y+1)*scale. Two matches suffice to abstain.
    """
    scale = 1_000_000
    low, high = 1, scale
    for amount, target in zip(amounts, targets):
        if not amount:
            if target:
                return []
            continue
        if target and (amount < 0) != (target < 0):
            return []
        x, y = int(abs(amount) * 100), int(abs(target) * 100)
        low = max(low, ((2*y - 1)*scale + 2*x - 1) // (2*x))
        high = min(high, ((2*y + 1)*scale - 1) // (2*x))
        if low > high:
            return []
    step = scale
    while step:
        first = ((low + step - 1) // step) * step
        if first <= high:
            return [Decimal(k) / scale for k in (first, first + step) if k <= high]
        step //= 10
    return []


@dataclass(frozen=True)
class _Rule:
    key: str
    label: str
    targets: tuple[Decimal | None, ...]
    reason: str
    source: _Source | None = None
    rate: Decimal | None = None
    learned: 'Learned | None' = None
    backtest: tuple[Decimal, ...] = ()

    @property
    def source_labels(self):
        if self.learned:
            return list(self.learned.labels.values())
        return [self.source.label] if self.source else []

    @property
    def formula(self):
        if self.learned:
            return re.sub(r'\b\w+\b', lambda m: self.learned.labels.get(m[0], m[0]), self.learned.formula)
        if not self.source:
            return None
        return self.source.label + ('' if self.rate == 1 else f' × {self.rate:f}')

    def apply(self, book: Ledger) -> tuple[Decimal | None, str]:
        if self.learned:
            try:
                return parse_amount(self.learned.apply(book)), self.reason
            except ValueError as exc:
                return None, f'本期提取规则无法应用，请人工复核。{exc}'
        if not self.source:
            return None, self.reason
        source = self.source
        account = book.accounts.get(source.code)
        if not account or source.code in book.incomplete_accounts:
            return None, '本期来源科目缺失或月度资料不全。'
        if account.name != source.name:
            return None, '本期科目名称变化，请确认取数口径。'
        value = money(getattr(account, source.side) * self.rate)
        if abs(value) > MONEY_LIMIT:
            return None, '计算结果超出金额范围。'
        return value, self.reason


def _history_rule(key: str, rows: _PeriodRows) -> _Rule:
    entries = [fields.get(key, (None, None)) for fields in rows.values()]
    labels = [name for name, _ in entries if name is not None]
    targets = tuple(amount for _, amount in entries)
    args = key, labels[-1], targets
    if None in targets:
        return _Rule(*args, '历史栏位或申报金额缺失。')
    if len(set(labels)) > 1:
        return _Rule(*args, '同一栏位编码的历史名称变化。')
    if len(set(targets)) < 3 or sum(bool(t) for t in targets) < 3:
        return _Rule(*args, '历史金额为常数或变化不足，至少需三种金额且有三期非零。')
    return _Rule(*args, '')


def _learn(rule: _Rule, sources: list[_Source], books: list[Ledger], learned: 'Learned | None') -> _Rule:
    targets = rule.targets
    match = None
    for source in sources:
        for rate in _rates(source.amounts, targets):
            if any(money(value * rate) != target for value, target in zip(source.amounts, targets)):
                continue
            # Both paths use canonical account references and omit unit coefficients.
            if match or (learned and learned.formula != rate_formula(account_ref(source.code, source.side), rate)):
                return replace(rule, reason='多个科目、方向或比例均通过回测，存在歧义。')
            match = replace(rule, reason='各期回测分差为零，仍须人工确认业务口径和适用比例。',
                            source=source, rate=rate)
    if learned:
        try:
            backtest = tuple(parse_amount(learned.apply(book)) for book in books)
        except ValueError as exc:
            return replace(rule, reason=f'提取规则历史回测失败。{exc}')
        if backtest != targets:
            return replace(rule, reason='提取规则历史回测存在差额，请核对取数口径。')
        return replace(rule, learned=learned, backtest=backtest,
                       reason=f'{learned.explanation}。各期回测分差为零，仍须人工确认业务口径。')
    if not match:
        return replace(rule, reason='无完整、名称一致且逐期精确匹配的科目发生额或固定比例。')
    if match.rate != 1:
        # A single large observation must not determine extra digits of the rate.
        amounts = match.source.amounts
        for i in range(len(targets)):
            rates = _rates(amounts[:i] + amounts[i+1:], targets[:i] + targets[i+1:])
            if rates != [match.rate]:
                return replace(rule, reason='留一回测无法稳定确认同一比例，请核对历史差异。')
    return match


def _review_redactor(names: set[str], private_keys: set[str] | None) -> Callable[[str], str]:
    if private_keys is not None:
        from .discovery import proposal_redactor
        return proposal_redactor(names, private_keys)

    def redact(text: str) -> str:
        for name in names:
            text = text.replace(name, '***')
        # Free text (including shared excerpts) may itself mention a balance or an identifier.
        return re.sub(r'\d+(?:[.,，．]\d+)*', '***', IDENTIFIERS.sub('***', text))

    return redact


def _review_entry(field: str, tax: str, rule: _Rule, periods: list[str], hits: list[dict],
                  redact: Callable[[str], str]) -> dict:
    """Only a unique, exact local match reaches this point. No amount rows leave the caller."""
    if rule.learned:
        # Distinct aliases keep even identifier-like codes unambiguous after masking.
        aliases = {ref: IDENTIFIERS.sub(f'masked{i}', ref) for i, ref in enumerate(rule.learned.labels, 1)}
        formula = re.sub(r'\b\w+\b', lambda m: aliases.get(m[0], m[0]), rule.learned.formula)
        sources = {aliases[ref]: redact(label) for ref, label in rule.learned.labels.items()}
    else:
        source = rule.source
        code = IDENTIFIERS.sub('masked', source.code)
        ref = account_ref(code, source.side)
        direction = '借方' if source.side == 'debit' else '贷方'
        formula = rate_formula(ref, rule.rate)
        sources = {ref: f'{code} {redact(source.name)} · {direction}发生额'}
    entry = {
        'field': field, 'label': redact(rule.label), 'tax_rate_field': False, 'tax': redact(tax),
        'history': {'periods': periods.copy(), 'source': LEDGER_SOURCE,
                    'distinct_values': len(set(rule.targets)), 'zero_periods': rule.targets.count(0)},
        'is_ledger_cross_check': False, 'candidate_count': 1,
        'candidates': [{'id': 'c1', 'formula': formula,
                        'sources': sources,
                        'errors_cents': [0] * len(periods), 'max_loo_error': '0'}],
    }
    if hits:
        entry['notes'] = [{'ref': hit['ref'], 'text': redact(hit['text'])} for hit in hits]
    return entry


def _review(payload: list[dict], reviewer: Callable[[list[dict]], dict[str, Decision]]) -> dict[str, Decision]:
    expected = {entry['field'] for entry in payload}
    result = reviewer(payload)
    if not isinstance(result, dict) or result.keys() != expected:
        raise ValueError('通用税表模型响应缺少栏位或含未知栏位。')
    checked = {}
    for field, item in result.items():
        if not isinstance(item, Decision):
            raise ValueError('通用税表模型响应格式无效。')
        # Revalidate even previously constructed Decision instances returned by the caller.
        decision = Decision.model_validate(vars(item), strict=True)
        if (decision.field != field or decision.candidate_id not in (None, 'c1')
                or not decision.explanation.strip()):
            raise ValueError('通用税表模型响应栏位不符、候选无效或解释为空。')
        checked[field] = decision
    return checked


_WRAP = Alignment(vertical='center', wrap_text=True)


def _append(sheet, values):
    cells = [Cell(sheet, value=value) for value in values]
    for cell in cells:
        if isinstance(cell.value, str):
            # Write literal strings even for leading '=', '+', '-', '@' and Excel error names.
            cell.data_type = 's'
        elif isinstance(cell.value, Decimal):
            cell.number_format = '#,##0.00'
        cell.alignment = _WRAP
    sheet.append(cells)


def _learned_inputs(books: list[Ledger], rules) -> dict[str, tuple[Decimal, ...]]:
    # A weighted formula may use a constant source omitted by the single-account search.
    refs = {ref for rule, _, _ in rules if rule.learned for ref in rule.learned.labels}
    if not refs:
        return {}
    return {ref: tuple(getattr(book.accounts[code], side) for book in books)
            for code in books[0].accounts for side in ('debit', 'credit')
            if (ref := account_ref(code, side)) in refs}


def _workbook(book: Ledger, groups, notices: list[str], decisions: dict[str, Decision]) -> bytes:
    workbook = Workbook()
    draft = workbook.active
    draft.title = '自定义税表草稿'
    evidence = workbook.create_sheet('历史回测')
    review_columns = ('模型解释', '模型置信度') if decisions else ()
    _append(draft, (*_COLUMNS[:-1], '草稿金额', '人工复核原因', '公式', '历史依据', '复核笔记', '本期账表期间',
                    *review_columns))
    _append(evidence, ('税种', '栏位编码', '栏位名称', '历史期间', '申报金额', '来源发生额', '回测金额', '差额'))
    for tax, periods, rules, inputs in groups:
        missing = 0
        for rule, references, field in rules:
            decision = decisions[field] if field else None
            review = (decision.explanation.strip(), decision.confidence) if decision else ()
            if decision and decision.candidate_id is None:
                amount, reason, formula = None, '模型未选择候选，请人工复核。', None
            else:
                amount, reason = rule.apply(book)
                formula = rule.formula
            missing += amount is None
            _append(draft, (book.period, tax, rule.key, rule.label, amount, reason, formula,
                            '、'.join(periods), references, '、'.join(book.source_periods or (book.period,)), *review))
            for i, (period, target) in enumerate(zip(periods, rule.targets)):
                if rule.learned:
                    labels = rule.learned.labels
                    base = (inputs[next(iter(labels))][i] if len(labels) == 1 else
                            '\n'.join(f'{label} {inputs[ref][i]:.2f}' for ref, label in labels.items()))
                    result = rule.backtest[i]
                else:
                    base = rule.source.amounts[i] if rule.source else None
                    result = money(base * rule.rate) if base is not None else None
                _append(evidence, (tax, rule.key, rule.label, period, target, base, result,
                                   result - target if result is not None else None))
        notices.append(f'{book.period} {tax} 自定义草稿共 {len(rules)} 栏，{missing} 栏留空。请人工复核后填报。')
    for sheet, widths in ((draft, (14, 20, 18, 26, 19, 44, 39, 39, 38, 25, 44, 16)),
                          (evidence, (20, 18, 26, 15, 19, 19, 19, 16))):
        for cell, width in zip(sheet[1], widths):
            sheet.column_dimensions[get_column_letter(cell.column)].width = width
            cell.fill = PatternFill('solid', fgColor='184C61')
            cell.font = Font(bold=True, color='FFFFFF')
        sheet.freeze_panes = 'E2'
        sheet.auto_filter.ref = sheet.dimensions
    data = BytesIO()
    workbook.save(data)
    return data.getvalue()


def build_custom_reports(files: list[tuple[str, bytes]], ledgers: list[Ledger], taxpayer: str | None,
                         notes: ReviewNotes, *, saved_fingerprint: str | None = None,
                         reviewer: Callable[[list[dict]], dict[str, Decision]] | None = None,
                         share_notes: bool = False, discovery=None,
                         replay_mappings=(), strict_replay: bool = False) -> tuple[dict[str, bytes], list[str]]:
    """Return one review workbook per future period. Normalized rows store their fingerprint separately."""
    groups, declared = _read(files)
    declared = same_taxpayer((declared, saved_fingerprint))
    if not groups:
        return {}, []
    same_taxpayer([declared, taxpayer, *(b.taxpayer for b in ledgers),
                   *(b.taxpayer_identity.fingerprint for b in ledgers if b.taxpayer_identity)])
    if any(not re.fullmatch(PERIOD_PATTERN, b.period) for b in ledgers):
        raise ValueError('余额表期间无效。')
    index = _ledger_index(b for b in ledgers if b.source_kind == LEDGER_SOURCE and not b.cumulative)
    notices = []
    # An empty final review can mean every candidate was rejected.
    replay_only = (strict_replay or bool(replay_mappings)) and reviewer is None and discovery is None
    if replay_only:
        from .discovery import Discovery
        discovery = Discovery(None, ReviewNotes(), list(replay_mappings), notices)
    if not declared or any(not b.taxpayer for b in index.values()):
        notices.append('自定义税表或余额表缺少纳税人识别号，请人工确认企业归属。')
    monthly = {p for p in index if p[4] == 'M'}
    available = {'M': monthly, 'Q': (index.keys() - monthly) | {quarter_for_month(p) for p in monthly}}
    reports = {}
    current = {}
    payload = []
    learned_by_field = {}
    names = {b.taxpayer_identity.name for b in ledgers if b.taxpayer_identity and b.taxpayer_identity.name}
    for (tax, frequency), history in sorted(groups.items()):
        periods = sorted(history)[-MAX_HISTORY:]
        if len(periods) < MIN_HISTORY:
            notices.append(f'{tax} {frequency} 至少需要 {MIN_HISTORY} 期同口径历史自定义申报表。')
            continue
        try:
            books = [_matching_ledger(p, index, LEDGER_SOURCE) for p in periods]
        except ValueError as exc:
            notices.append(f'{tax} 历史单期余额表不完整。{exc}')
            continue
        future = sorted(p for p in available[frequency] if p > periods[-1])
        if not future:
            notices.append(f'{tax} 历史已至 {periods[-1]}，请补充后续未申报期间的单期余额表。')
            if reviewer is None and discovery is None:
                continue
        rows = {p: history[p] for p in periods}
        keys = dict.fromkeys(k for fields in rows.values() for k in fields)
        histories = [_history_rule(key, rows) for key in keys]
        proposals = {}
        if discovery is not None:
            eligible = [rule for rule in histories if not rule.reason]
            if replay_only:
                # Only known keys can be validated without asking a proposer for new terms.
                eligible = [r for r in eligible if (tax, r.key, frequency) in discovery.previous]
            if eligible:
                specs = [FieldSpec(rule.key, rule.label, tax) for rule in eligible]
                targets = {rule.key: rule.targets for rule in eligible}
                proposals = discovery.discover(specs, books, targets)
        redact = _review_redactor(names, set(keys) if discovery is not None else None)
        sources = [] if replay_only else _sources(books)
        rules = []
        for rule in histories:
            key = rule.key
            if discovery is not None and (tax, key) in discovery.blocked:
                rule = replace(rule, reason='提取规则存在歧义或未通过校验，请人工复核。')
            elif replay_only and not rule.reason and key not in proposals:
                rule = replace(rule, reason='没有已确认的取数配置，请人工复核。')
            elif not rule.reason:
                rule = _learn(rule, sources, books, proposals.get(key))
            hits = notes.search(FieldSpec(key, rule.label, tax), rule.source_labels)
            references = '\n'.join(f"{hit['ref']} {hit['text']}" for hit in hits)
            field = None
            if reviewer is not None and (rule.source or rule.learned):
                field = f'custom_{len(payload) + 1}'
                payload.append(_review_entry(field, tax, rule, periods, hits if share_notes else [], redact))
                if rule.learned:
                    learned_by_field[field] = rule.learned
            rules.append((rule, references, field))
        if reviewer is not None and not any(field for _, _, field in rules):
            cadence = '月报' if frequency == 'M' else '季报'
            notices.append(f'{tax}（{cadence}）没有可提交模型审阅的候选规则，未生成该税种草稿。请核对历史金额和科目口径。')
            continue
        inputs = _learned_inputs(books, rules) if future else {}
        for period in future:
            try:
                if period not in current:
                    current[period] = _matching_ledger(period, index, LEDGER_SOURCE)
            except ValueError as exc:
                notices.append(f'{tax} {exc}')
                continue
            reports.setdefault(period, []).append((tax, periods, rules, inputs))
    decisions = _review(payload, reviewer) if payload else {}
    for field, learned in learned_by_field.items():
        if decisions[field].candidate_id == 'c1':
            discovery.confirm(learned)
    output = {f'custom_{period}.xlsx': _workbook(current[period], reports[period], notices, decisions)
              for period in sorted(reports)}
    return output, notices
