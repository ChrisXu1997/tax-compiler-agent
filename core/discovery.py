"""Model-led account selection and deterministic, company-scoped replay."""
from dataclasses import dataclass
from decimal import Decimal
import json
import re
from typing import Callable

from pydantic import Field

from .formula import Formula, weighted_formula
from .proposal_types import Proposal, Term
from .review_notes import IDENTIFIERS, ReviewNotes
from .review_redaction import redact_note
from .schema import (FORM_BY_KEY, LEDGER_SOURCE, MAX_HISTORY, MIN_HISTORY, STAMP_GOODS,
                     FieldSpec, Ledger, Return, RuleModel, accepts_company_formula,
                     account_ref, money, parse_amount)
from .weight_fit import ambiguous_weights, fit_weights

MAX_PAYLOAD = 24_000
DIRECTIONS = {'debit': '借方', 'credit': '贷方'}


class MappingRecord(RuleModel):
    tax: str
    field: str
    label: str
    formula: str
    status: str
    periods: list[str] = Field(max_length=MAX_HISTORY)
    sources: dict[str, str] = Field(min_length=1, max_length=8)
    weights: dict[str, Decimal] = Field(min_length=1, max_length=8)
    explanation: str
    estimated: bool = False


class Trial(RuleModel):
    tax: str
    field: str
    label: str
    formula: str
    amount: Decimal
    period: str
    status: str
    sources: dict[str, str]
    weights: dict[str, Decimal]


def _source_label(code: str, name: str, side: str) -> str:
    return f'{code} {name} · {DIRECTIONS[side]}发生额'


def _resolve(book: Ledger, ref: str) -> tuple[str, Decimal]:
    raw, side = ref.rsplit('_', 1)
    code = raw.removeprefix('a_').replace('_', '.')
    source = book.accounts.get(code)
    if (source is None or code in book.incomplete_accounts or side not in DIRECTIONS
            or ref != account_ref(code, side) or book.cumulative or book.source_kind != LEDGER_SOURCE):
        raise ValueError(f'{book.period} 缺少完整的科目来源 {ref}。')
    return _source_label(code, source.name, side), getattr(source, side)


@dataclass(frozen=True)
class Learned:
    record: MappingRecord
    expression: Formula

    @property
    def formula(self) -> str:
        return self.record.formula

    @property
    def labels(self) -> dict[str, str]:
        return self.record.sources

    @property
    def explanation(self) -> str:
        return self.record.explanation

    def apply(self, book: Ledger) -> Decimal:
        values = {}
        for ref, label in self.labels.items():
            current, values[ref] = _resolve(book, ref)
            if current != label:
                raise ValueError(f'{book.period} 科目名称有变化，请核实 {label}。')
        amount = parse_amount(money(self.expression.calculate(values)))
        if self.record.field == STAMP_GOODS.base and amount < 0:
            raise ValueError('合同计税依据为负，请核对冲销。')
        return amount


def _trend(values: tuple[Decimal, ...]) -> str:
    """Direction of change only. Never send raw balances or filed amounts."""
    return ''.join('↑' if b > a else '↓' if b < a else '=' for a, b in zip(values, values[1:]))


def proposal_redactor(names: set[str], private_keys: set[str], known: set[str] | None = None) -> Callable[[str], str]:
    """Share the same free-text masking policy across discovery and final custom review."""
    secrets = names | {key for key in private_keys if not key.isdecimal()}
    pattern = re.compile('|'.join(map(re.escape, sorted(secrets, key=len, reverse=True)))) if secrets else None

    def redact(text: str) -> str:
        if pattern:
            text = pattern.sub('***', text)
        return redact_note(IDENTIFIERS.sub('***', text), known or set())

    return redact


def _catalog(books: list[Ledger], redact: Callable[[str], str]) -> tuple[list[dict], dict[str, str]]:
    common = set.intersection(*(book.accounts.keys() - book.incomplete_accounts.keys() for book in books))
    result, codes = [], {}
    for code in sorted(common):
        rows = [book.accounts[code] for book in books]
        if len({row.name for row in rows}) != 1:
            continue
        trends = {}
        for side in DIRECTIONS:
            values = tuple(getattr(row, side) for row in rows)
            if any(values):
                trends[side] = _trend(values)
        if trends:
            alias = f'masked_{len(codes) + 1}' if IDENTIFIERS.search(code) else code
            codes[alias] = code
            result.append({'code': alias, 'name': redact(rows[0].name),
                           'path': alias.split('.'), 'sides': list(trends), 'changes': trends})
    return result, codes


def _size(item) -> int:
    return len(json.dumps(item, ensure_ascii=False, separators=(',', ':')).encode('utf-8'))


def _pages(entry: dict, accounts: list[dict]):
    budget = MAX_PAYLOAD - _size([entry])
    page = []
    left = budget
    for row in accounts:
        size = _size(row) + 1
        if size > budget:
            raise ValueError('企业科目资料过长，请精简名称和说明。')
        if left < size:
            yield dict(entry, accounts=page)
            page, left = [], budget
        page.append(row)
        left -= size
    if page:
        yield dict(entry, accounts=page)


def _select(propose: Callable, batch: list[dict]) -> dict[str, Proposal]:
    proposals = propose(batch)
    if not isinstance(proposals, dict) or proposals.keys() != {r['field'] for r in batch}:
        raise ValueError('模型提取响应未逐栏对应。')
    for row in batch:
        item = proposals[row['field']]
        allowed = {(r['code'], side) for r in row['accounts'] for side in r['sides']}
        if (not isinstance(item, Proposal) or item.field != row['field']
                or any((term.code, term.side) not in allowed for term in item.terms)):
            raise ValueError('模型提取来源超出本企业可用科目和方向。')
    return proposals


def _suggest(propose: Callable, entries: list[dict], catalog: list[dict]) -> dict[str, Proposal]:
    """Large charts are screened by the model in pages, then considered together."""
    batch, result = [], {}
    for entry in entries:
        pages = list(_pages(entry, catalog))
        if len(pages) > 1:
            codes = set()
            screen = dict(entry, history=dict(entry['history'], stage='分组筛选可能相关的来源，待合并后判断'))
            for page in _pages(screen, catalog):
                item = _select(propose, [page])[entry['field']]
                codes.update(term.code for term in item.terms)
            pages = list(_pages(entry, [row for row in catalog if row['code'] in codes]))
            if len(pages) > 1:
                raise ValueError('模型筛选出的科目范围仍然过大，请按核算范围补充说明。')
        if not pages:
            continue
        row, = pages
        if batch and (len(batch) >= 8 or _size([*batch, row]) > MAX_PAYLOAD):
            result.update(_select(propose, batch))
            batch = []
        batch.append(row)
    if batch:
        result.update(_select(propose, batch))
    return result


def _entry(spec: FieldSpec, books: list[Ledger], target: tuple[Decimal, ...], hits: list[dict],
           field: str, redact: Callable[[str], str]) -> dict:
    entry = {'field': field, 'label': redact(spec.label),
             'tax': redact(spec.tax), 'accounts': [],
             'history': {'periods': [book.period for book in books] if target else [],
                         'changes': _trend(target), 'distinct_values': len(set(target)),
                         'stage': '按历史申报寻找来源' if target else '无历史，仅提出有依据的明确权重，供独立试算'}}
    if hits:
        entry['notes'] = [{'ref': hit['ref'], 'text': redact(hit['text'])} for hit in hits]
    return entry


class ReplayMismatch(ValueError):
    """New proposals may be revised once when a local accounting check fails."""


def _build(spec: FieldSpec, books: list[Ledger], target: tuple[Decimal, ...],
           proposal: Proposal, prior: MappingRecord | None = None) -> Learned:
    refs = [account_ref(term.code, term.side) for term in proposal.terms]
    labels = {ref: _resolve(books[0], ref)[0] for ref in refs}
    columns = tuple(tuple(_resolve(book, ref)[1] for book in books) for ref in refs)
    estimated = proposal.terms[0].weight is None
    if estimated:
        fitted = fit_weights(columns, target)
        if fitted is None:
            raise ReplayMismatch('缺少可唯一求解且留一稳定的分摊比例。')
        weights = dict(zip(refs, fitted))
    else:
        weights = {ref: Decimal(term.weight) for ref, term in zip(refs, proposal.terms)}
    formula = weighted_formula(weights)
    if prior and (prior.formula != formula or prior.sources != labels or prior.weights != weights
                  or spec.label != prior.label):
        raise ValueError('来源、名称或比例与已保存的配置不一致。')
    record = MappingRecord(tax=spec.tax, field=spec.key, label=spec.label, weights=weights,
                           formula=formula, sources=labels, estimated=estimated,
                           periods=[book.period for book in books] if target else [],
                           status='复用并重新验证' if prior else '已通过历史回放',
                           explanation=proposal.explanation)
    learned = Learned(record, Formula.parse(formula, set(labels)))
    if target:
        for book, expected in zip(books, target, strict=True):
            delta = learned.apply(book) - expected
            if delta:
                raise ReplayMismatch(f'{book.period} 试算减实报差额 {delta:+,.2f} 元。')
        if len(set(target)) < 2 or any(len(set(series)) < 2 for series in columns):
            raise ValueError('历史栏位或来源缺少变化，无法验证取数。')
        common = set.intersection(*(b.accounts.keys() - b.incomplete_accounts.keys() for b in books))
        series = {account_ref(code, side): tuple(getattr(b.accounts[code], side) for b in books)
                  for code in common if len({b.accounts[code].name for b in books}) == 1
                  for side in DIRECTIONS}
        if ambiguous_weights(series, target, weights):
            raise ValueError('其他来源也可能解释实报，存在歧义，需核实分摊依据。')
    return learned


def _as_proposal(record: MappingRecord | Trial) -> Proposal:
    terms = []
    for ref, weight in record.weights.items():
        raw, side = ref.rsplit('_', 1)
        terms.append(Term(code=raw.removeprefix('a_').replace('_', '.'), side=side,
                          weight=None if isinstance(record, MappingRecord) and record.estimated
                          else format(weight.normalize(), 'f')))
    return Proposal(field=record.field, terms=terms, explanation=record.explanation
                    if isinstance(record, MappingRecord) else '沿用试算口径，已与实报核对。')


class Discovery:
    """One import transaction. Only mappings selected in the final review are committed."""

    def __init__(self, propose: Callable, notes: ReviewNotes, previous: list[MappingRecord], notices: list[str],
                 *, names: set[str] | None = None):
        self.propose, self.notes, self.notices = propose, notes, notices
        self.names = names or set()
        self.previous = {(r.tax, r.field, r.periods[-1][4]): r for r in previous if r.periods}
        self.confirmed: list[MappingRecord] = []
        self.blocked: set[tuple[str, str]] = set()

    def confirm(self, learned: Learned) -> None:
        self.confirmed.append(learned.record)

    def _request(self, specs, books, targets, *, revise: dict[str, Proposal] | None = None):
        if not specs:
            return {}
        private_keys = {spec.key for spec in specs if spec.key not in FORM_BY_KEY}
        names = {b.taxpayer_identity.name for b in books if b.taxpayer_identity and b.taxpayer_identity.name}
        names.update(self.names)
        catalog, codes = _catalog(books, proposal_redactor(names, private_keys))
        redact = proposal_redactor(names, private_keys, set(codes))
        labels = [f'{code} {books[0].accounts[code].name}' for code in codes.values()]
        entries, fields = [], {}
        aliases = {value: alias for alias, value in codes.items()}
        number = 0
        for spec in specs:
            if revise is not None and spec.key not in revise:
                continue
            field = spec.key
            while field in private_keys:
                number += 1
                field = f'custom_{number}'
            fields[field] = spec.key
            hits = self.notes.search(spec, labels)
            entry = _entry(spec, books, targets.get(spec.key, ()), hits, field, redact)
            if revise is not None:
                # Do not share the exception. It contains the private amount difference.
                entry['history'].update(
                    feedback='上次提案未通过逐期实报或留一验证。仅允许修正一次，证据不足请放弃。',
                    previous_terms=[dict(code=aliases[t.code], side=t.side, weight=t.weight)
                                    for t in revise[spec.key].terms],
                )
            entries.append(entry)

        # Validate against the public catalog first. Only local rules use the original identifiers.
        result = {}
        for field, proposal in _suggest(self.propose, entries, catalog).items():
            key = fields[field]
            terms = [Term(code=codes[term.code], side=term.side, weight=term.weight) for term in proposal.terms]
            result[key] = Proposal(field=key, terms=terms, explanation=proposal.explanation)
        return result

    def discover(self, specs: list[FieldSpec], books: list[Ledger], targets: dict[str, tuple[Decimal, ...]]):
        if not specs or not MIN_HISTORY <= len(books) <= MAX_HISTORY or books[0].source_kind != LEDGER_SOURCE:
            return {}
        prior = {s.key: self.previous.get((s.tax, s.key, books[-1].period[4])) for s in specs}
        fresh = [s for s in specs if not prior[s.key]]
        proposed = self._request(fresh, books, targets)
        result, revise = {}, {}
        for attempt in range(2):
            if attempt:
                if not revise:
                    break
                proposed = self._request(fresh, books, targets, revise=revise)
            for spec in specs:
                if attempt and spec.key not in revise:
                    continue
                old = prior[spec.key]
                item = _as_proposal(old) if old else proposed.get(spec.key)
                if not item or not item.terms:
                    reason = item.explanation if item else '未找到各期一致且有发生额的科目来源。'
                    self.blocked.add((spec.tax, spec.key))
                    self.notices.append(f'{spec.tax} · {spec.label} 模型未提取口径，已留空。{reason}')
                    continue
                try:
                    learned = _build(spec, books, targets[spec.key], item, old)
                except ValueError as exc:
                    message = f'{spec.tax} · {spec.label} 未通过企业取数验证。{exc}'
                    if old:
                        raise ValueError(message + ' 已保留上次配置，请核对本次资料。') from exc
                    if not attempt and isinstance(exc, ReplayMismatch):
                        revise[spec.key] = item
                        self.notices.append(message + ' 已请求模型修正一次。')
                        continue
                    self.blocked.add((spec.tax, spec.key))
                    self.notices.append(message + ' 已留空。')
                else:
                    if attempt:
                        learned.record.status = '模型修正后通过历史回放'
                    result[spec.key] = learned
        return result

    def trial(self, ledgers: list[Ledger], returns: list[Return], saved: list[Trial]) -> list[Trial]:
        """Keep unverified suggestions outside the rulebook and training rows."""
        actuals = {row.period: row for row in returns}
        books = {b.period: b for b in ledgers if b.source_kind == LEDGER_SOURCE and not b.cumulative}
        waiting, prior, failed = [], {}, set()
        for item in saved:
            actual = actuals.get(item.period)
            if actual is None or item.field not in actual.amounts:
                waiting.append(item)
            else:
                delta = item.amount - actual.amounts[item.field]
                status = '实报吻合' if not delta else f'实报不符，试算减实报 {delta:+,.2f} 元，暂停试算'
                self.notices.append(f'{item.period} {item.label} {status}。')
                if delta:
                    failed.add(item.field)
            prior[item.field] = item
        # One filed contradiction invalidates every pending use of that field, including later periods.
        waiting = [t for t in waiting if t.field not in failed]
        if not books or len(actuals) >= MIN_HISTORY or len({p[4] for p in books}) != 1:
            return [] if len(actuals) >= MIN_HISTORY else waiting
        period = max(books)
        if period in actuals or any(p >= period for p in actuals):
            return waiting
        book = books[period]
        specs = [s for s in FORM_BY_KEY.values() if accepts_company_formula(s)
                 and (not actuals or any(s.key in r.amounts for r in returns)) and s.key not in failed
                 and not any(t.period == period and t.field == s.key for t in waiting)]
        proposed = self._request([s for s in specs if s.key not in prior], [book], {})
        for spec in specs:
            old = prior.get(spec.key)
            proposal = _as_proposal(old) if old else proposed.get(spec.key)
            if not proposal or not proposal.terms:
                continue
            try:
                learned = _build(spec, [book], (), proposal)
                if old and (old.sources != learned.labels or old.formula != learned.formula):
                    raise ValueError('科目口径有变化。')
                for row in returns:
                    if spec.key in row.amounts and (row.period not in books or
                            learned.apply(books[row.period]) != row.amounts[spec.key]):
                        raise ValueError(f'{row.period} 现有实报未通过核对。')
                amount = learned.apply(book)
            except ValueError as exc:
                self.notices.append(f'{spec.label} 暂不试算。{exc}')
                continue
            waiting.append(Trial(field=spec.key, label=spec.label, tax=spec.tax, period=period,
                                 amount=amount, formula=learned.formula, sources=learned.labels,
                                 weights=learned.record.weights, status='未经历史验证，仅供试算'))
        return waiting
