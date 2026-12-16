"""Local single-company inbox, incremental learning and generation of unfiled drafts."""
from dataclasses import dataclass, replace
from hashlib import sha256
from pathlib import Path
from typing import Literal

from filelock import FileLock, Timeout
from pydantic import Field, ValidationError

from .data_io import _add_ledger_export, atomic_write, merge_imported_return, parse_mixed_uploads
from .filing_verify import split_filed
from .filing_workflow import (FilingRun, IncompleteHistory, Rules, compile_company_rules,
                              execute_company, validate_input_taxpayer)
from .custom_report import build_custom_reports, merge_custom_history
from .review_notes import ReviewNotes
from .schema import DUE_FIELDS, Ledger, Return, RuleModel
from .tax_executor import Line
from .taxpayer import same_taxpayer
from .workspace import _merge_update, _portion, dump_rulebook, parse_rulebook

MAX_MEMORY = 64 * 1024 * 1024


class Memory(RuleModel):
    version: Literal[1] = 1
    ledgers: list[Ledger] = Field(default_factory=list)
    returns: list[Return] = Field(default_factory=list)
    documents: list[str] = Field(default_factory=list)
    feedback: list[str] = Field(default_factory=list)
    custom: list[str] = Field(default_factory=list)
    custom_fingerprint: str | None = Field(default=None, pattern=r'^[0-9a-f]{64}$')
    paused: list[str] = Field(default_factory=list)
    rulebook: str = ''
    pending: list[str] = Field(default_factory=list)

    def notes(self) -> ReviewNotes:
        # Keep import limits per batch. Reuse stable document numbers across batches.
        texts = [*self.documents]
        if self.feedback:
            texts.append(''.join(self.feedback))
        lines = {}
        for number, text in enumerate(texts, 1):
            parsed = ReviewNotes.parse([('note.md', text.encode())])
            for ref, line in parsed.lines:
                lines.setdefault(line, f'D{number}-{ref.split("-")[1]}')
        return ReviewNotes(tuple((ref, line) for line, ref in lines.items()))

    def add(self, files: list[tuple[str, bytes]], notices: list[str]) -> None:
        custom = []
        ledgers, returns, documents = parse_mixed_uploads(files, notice=notices.append, custom=custom)
        validate_input_taxpayer((*self.ledgers, *self.returns, *ledgers, *returns), ())
        indexed = {}
        for item in self.ledgers + ledgers:
            _add_ledger_export(indexed, item, separate_sources=True)
        self.ledgers = [replace(item, taxpayer_identity=None) for item in indexed.values()]
        forms = {item.period: item for item in self.returns}
        for form in returns:
            prior = forms.get(form.period)
            forms[form.period] = merge_imported_return(prior, form) if prior else form
        self.returns = list(forms.values())
        ReviewNotes.parse(documents)
        for _, data in documents:
            text = data.decode('utf-8-sig')
            if text not in self.documents:
                self.documents.append(text)
        if custom:
            normalized, fingerprint = merge_custom_history(self.custom_files(), custom)
            self.custom_fingerprint = same_taxpayer((self.custom_fingerprint, fingerprint))
            self.custom = [data.decode() for _, data in normalized]

    def custom_files(self) -> list[tuple[str, bytes]]:
        return [(f'{i}.tax.csv', text.encode()) for i, text in enumerate(self.custom)]


@dataclass(frozen=True)
class Generation:
    run: FilingRun
    rules: Rules
    custom: dict[str, bytes]
    counts: tuple[int, int, int]
    revision: str
    feedback: tuple[str, ...]
    notes: ReviewNotes


def _learn(memory: Memory, previous: Rules, notes: ReviewNotes) -> Rules:
    memory.pending = []
    memory.paused = []
    if not memory.returns or not memory.ledgers:
        if not memory.custom:
            memory.pending.append('请继续导入已申报税表和对应账表，每个税种至少 4 期。')
        return ()
    try:
        current = compile_company_rules(memory.ledgers, memory.returns, previous=previous, notes=notes, offline=True)
    except IncompleteHistory as combined_error:
        # A newly introduced tax with too few examples must not suppress another ready tax.
        ready = []
        for tax in DUE_FIELDS:
            forms = [part for item in memory.returns if (part := split_filed(item, {tax})) is not None]
            if not forms:
                continue
            try:
                ready.extend(compile_company_rules(memory.ledgers, forms, previous=previous, notes=notes, offline=True))
            except IncompleteHistory as exc:
                if len({form.period[4] for form in forms}) > 1:
                    raise
                memory.paused.append(tax)
                memory.pending.append(f'{tax} 暂停出表 · {exc}')
        if not ready and not memory.pending:
            raise combined_error
        current = tuple(ready)
    return _merge_update(previous, current) if previous else current


def _read(path: Path) -> tuple[Memory, str]:
    try:
        with path.open('rb') as stream:
            data = stream.read(MAX_MEMORY + 1)
    except FileNotFoundError:
        return Memory(), ''
    if len(data) > MAX_MEMORY:
        raise ValueError('自动出表资料超过本地容量限制，请备份后整理。')
    try:
        return Memory.model_validate_json(data), sha256(data).hexdigest()
    except ValidationError as exc:
        raise ValueError('本地自动出表资料损坏或版本不匹配，已停止写入。请恢复备份。') from exc


def _update(home: Path, files: list[tuple[str, bytes]], feedback: str = '', expected: str = '') -> Generation:
    path = home / 'memory.json'
    memory, revision = _read(path)
    if feedback and revision != expected:
        raise ValueError('本地资料已经更新，请刷新后重新核对。')
    notices = []
    if files:
        memory.add(files, notices)
    if feedback and feedback not in memory.feedback:
        memory.feedback.append(feedback)
    previous = parse_rulebook(memory.rulebook.encode()) if memory.rulebook else ()
    taxpayer = validate_input_taxpayer((*memory.ledgers, *memory.returns), previous)
    custom = memory.custom_files()
    taxpayer = same_taxpayer((taxpayer, memory.custom_fingerprint))
    notes = memory.notes()
    saved = _learn(memory, previous, notes) if files or feedback else previous
    rules = tuple(_portion(rule, active) for rule in saved
                  if (active := rule.historical_tax_burden.keys() - set(memory.paused)))
    notices.extend(memory.pending)
    if any(item.taxpayer is None for item in (*memory.ledgers, *memory.returns)):
        notices.append('部分资料未提供纳税人识别号，请确认都属于本企业。')
    run = execute_company(memory.ledgers, rules) if rules else FilingRun((), ())
    books, issues = build_custom_reports(custom, memory.ledgers, taxpayer, notes,
                                         saved_fingerprint=memory.custom_fingerprint)
    if files or feedback:
        memory.rulebook = dump_rulebook(saved) if saved else ''
        data = memory.model_dump_json().encode()
        if len(data) > MAX_MEMORY:
            raise ValueError('自动出表资料超出 64 MiB，未保存本次导入。')
        revision = sha256(data).hexdigest()
        atomic_write(path, data)
    counts = len(memory.ledgers), len(memory.returns), len(memory.documents)
    return Generation(FilingRun(run.drafts, (*notices, *run.notices, *issues)), rules, books, counts,
                      revision, tuple(memory.feedback), notes)


def _locked_update(home: Path, *args) -> Generation:
    home.mkdir(parents=True, exist_ok=True)
    try:
        with FileLock(str(home / 'memory.lock'), timeout=5):
            return _update(home, *args)
    except Timeout as exc:
        raise ValueError('正在更新企业资料，请稍后重试。') from exc


def generate(home: Path, files: list[tuple[str, bytes]] | None = None) -> Generation:
    """A read without uploads replays saved rules. Drafts are never training labels."""
    if not files:
        return _update(home, [])
    return _locked_update(home, files)


def save_feedback(home: Path, revision: str, period: str, line: Line,
                  revised: str, reason: str, scope: str) -> Generation:
    memo = ReviewNotes.correction(period, line.field, line.amount, revised, reason, scope)
    return _locked_update(home, [], memo, revision)
