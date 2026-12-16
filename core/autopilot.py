"""Local single-company inbox, incremental learning and generation of unfiled drafts."""
from dataclasses import dataclass, replace
from datetime import datetime
from hashlib import sha256

from pathlib import Path
from typing import Literal

from filelock import FileLock, Timeout
from pydantic import Field, ValidationError

from .data_io import _add_ledger_export, atomic_write, merge_imported_return, parse_mixed_uploads
from .discovery import Discovery, MappingRecord, Trial
from .prompts import PROPOSAL_PROMPT, SYSTEM_PROMPT
from .filing_verify import split_filed
from .filing_workflow import (FilingRun, IncompleteHistory, Rules, compile_company_rules,
                              execute_company, validate_input_taxpayer)
from .custom_report import build_custom_reports, merge_custom_history
from .review_notes import ReviewNotes
from .review_redaction import sanitize_review
from .schema import DUE_FIELDS, Ledger, Return, RuleModel
from .tax_executor import Line
from .taxpayer import same_taxpayer
from .workspace import _merge_update, _portion, dump_rulebook, parse_rulebook

MAX_MEMORY = 64 * 1024 * 1024


class ReviewItem(RuleModel):
    tax: str
    field: str
    label: str
    candidate_id: str | None
    confidence: float
    explanation: str


class Receipt(RuleModel):
    reviewed_at: str
    model: str
    prompt_sha256: str
    share_notes: bool
    decisions: list[ReviewItem]
    mappings: list[MappingRecord] = Field(default_factory=list)
    proposal_prompt_sha256: str | None = None


class Memory(RuleModel):
    last_receipt: Receipt | None = None
    trials: list[Trial] = Field(default_factory=list)
    mappings: list[MappingRecord] = Field(default_factory=list)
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
    name_fingerprints: dict[str, int] = Field(default_factory=dict)
    reviewed_workspace: bool = False

    def notes(self) -> ReviewNotes:
        # Keep import limits per batch. Reuse stable document numbers across batches.
        lines = {}
        # Parse individual corrections within the per-upload budget. Newer evidence wins ties.
        offset = 0
        corrections = []
        for memo in self.feedback:
            parsed = ReviewNotes.parse([('feedback.txt', memo.encode())])
            for ref, line in parsed.lines:
                corrections.append((line, f'D{len(self.documents) + 1}-L{offset + int(ref.split("-L")[1])}'))
            offset += len(memo.splitlines())
        for line, ref in reversed(corrections):
            lines.setdefault(line, ref)
        for number, text in enumerate(self.documents, 1):
            parsed = ReviewNotes.parse([('note.md', text.encode())])
            for ref, line in parsed.lines:
                lines.setdefault(line, f'D{number}-{ref.split("-")[1]}')
        return ReviewNotes(tuple((ref, line) for line, ref in lines.items()))

    def protected_names(self, notes: ReviewNotes) -> set[str]:
        """Recover only names embedded in local source labels or excerpts after reopening."""
        missing = dict(self.name_fingerprints)
        names = set()
        if not missing:
            return names
        labels = {a.name for book in self.ledgers for a in book.accounts.values()}
        labels.update(text for _, text in notes.lines)
        labels.update(line for csv in self.custom for line in csv.splitlines())
        for label in labels:
            for width in set(missing.values()):
                if not 1 <= width <= 160:
                    continue
                for i in range(len(label) - width + 1):
                    fragment = label[i:i + width]
                    digest = sha256(fragment.encode()).hexdigest()
                    if digest in missing:
                        names.add(fragment)
                        del missing[digest]
                        if not missing:
                            return names
        return names

    def add(self, files: list[tuple[str, bytes]], notices: list[str]) -> None:
        custom = []
        ledgers, returns, documents = parse_mixed_uploads(files, notice=notices.append, custom=custom)
        for item in ledgers:
            if item.taxpayer_identity and (name := item.taxpayer_identity.name):
                self.name_fingerprints[sha256(name.encode()).hexdigest()] = len(name)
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
    receipt: Receipt | None = None
    mappings: tuple[MappingRecord, ...] = ()
    trials: tuple[Trial, ...] = ()

    @property
    def reviewed(self) -> int:
        return len(self.receipt.decisions) if self.receipt else 0


@dataclass(frozen=True)
class Inventory:
    revision: str
    counts: tuple[int, int, int]
    feedback_count: int
    custom_count: int
    pending: tuple[str, ...]
    last_model: str | None
    reviewed_at: str | None


def inventory(home: Path) -> Inventory:
    memory, revision = _read(home / 'memory.json')
    return Inventory(revision, (len(memory.ledgers), len(memory.returns), len(memory.documents)),
                     len(memory.feedback), len(memory.custom), tuple(memory.pending),
                     memory.last_receipt.model if memory.last_receipt else None,
                     memory.last_receipt.reviewed_at if memory.last_receipt else None)


def _learn(memory: Memory, previous: Rules, notes: ReviewNotes, *, reviewer=None,
           model: str | None = None, share_notes: bool = False, discovery=None) -> Rules:
    options = dict(offline=reviewer is None, previous=previous, notes=notes, discovery=discovery,
                   reviewer=reviewer, model=model, share_notes=share_notes and bool(notes.lines))
    memory.pending = []
    memory.paused = []
    if not memory.returns or not memory.ledgers:
        if not memory.custom:
            memory.pending.append('请继续导入已申报税表和对应账表，每个税种至少 4 期。')
        return ()
    try:
        current = compile_company_rules(memory.ledgers, memory.returns, **options)
    except IncompleteHistory as combined_error:
        # A newly introduced tax with too few examples must not suppress another ready tax.
        ready = []
        for tax in DUE_FIELDS:
            forms = [part for item in memory.returns if (part := split_filed(item, {tax})) is not None]
            if not forms:
                continue
            try:
                ready.extend(compile_company_rules(memory.ledgers, forms, **options))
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


def _store(path: Path, memory: Memory) -> str:
    data = memory.model_dump_json().encode()
    if len(data) > MAX_MEMORY:
        raise ValueError('自动出表资料超出 64 MiB，未保存本次导入。')
    atomic_write(path, data)
    return sha256(data).hexdigest()


def _update(home: Path, files: list[tuple[str, bytes]], feedback: str = '', expected: str | None = None,
            service=None, share_notes: bool = False) -> Generation:
    path = home / 'memory.json'
    memory, revision = _read(path)
    if expected is not None and revision != expected:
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
    write = bool(files or feedback or service is not None)
    reviewed = []
    shared = notes if share_notes else ReviewNotes()
    names = memory.protected_names(shared) if service is not None else set()

    def review(payload):
        decisions = service.review(sanitize_review(payload, names))
        if decisions.keys() != {row['field'] for row in payload}:
            raise ValueError('模型未完整审阅提交的候选栏位。')
        for row in payload:
            decision = decisions[row['field']]
            reviewed.append(ReviewItem(tax=row['tax'], label=row['label'], **decision.model_dump()))
        return decisions

    reviewer = review if service is not None else None
    discovery = None
    if service is not None:
        discovery = Discovery(service.propose, shared, memory.mappings, notices, names=names)
        if memory.trials or not custom or memory.returns:
            memory.trials = discovery.trial(memory.ledgers, memory.returns, memory.trials)
    saved = (_learn(memory, previous, notes, reviewer=reviewer, discovery=discovery,
                    model=service.model if service else None, share_notes=share_notes) if write else previous)
    if service is not None:
        reviewed_taxes = {item.tax for item in reviewed}
        unsupported = {tax for rule in saved for tax in rule.historical_tax_burden} - reviewed_taxes - set(memory.paused)
        for tax in sorted(unsupported):
            memory.paused.append(tax)
            memory.pending.append(f'{tax} 没有可审阅的候选规则，已暂停出表。请核对历史账表与申报口径。')
    rules = tuple(_portion(rule, active) for rule in saved
                  if (active := rule.historical_tax_burden.keys() - set(memory.paused)))
    notices.extend(memory.pending)
    if any(item.taxpayer is None for item in (*memory.ledgers, *memory.returns)):
        notices.append('部分资料未提供纳税人识别号，请确认都属于本企业。')
    run = execute_company(memory.ledgers, rules) if rules else FilingRun((), ())
    books, issues = build_custom_reports(custom, memory.ledgers, taxpayer, notes,
                                         saved_fingerprint=memory.custom_fingerprint,
                                         reviewer=reviewer, share_notes=share_notes, discovery=discovery,
                                         replay_mappings=memory.mappings if not write else (),
                                         strict_replay=memory.reviewed_workspace and not write)
    if discovery is not None:
        # A completed review covers all saved history. A rejected mapping must not reappear on read.
        memory.reviewed_workspace = True
        current = {(m.tax, m.field, m.periods[-1][4]): m for m in discovery.confirmed}
        memory.mappings = list(current.values())
    active_mappings = memory.mappings
    if service is not None and not reviewed:
        if run.drafts or books:
            notices.append('没有可供模型审阅的候选。请补充有变化的历史账表与申报记录。')
        run, books = FilingRun((), run.notices), {}
    receipt = Receipt(reviewed_at=datetime.now().astimezone().isoformat(timespec='seconds'),
                      model=service.model, prompt_sha256=sha256(SYSTEM_PROMPT.encode()).hexdigest(),
                      proposal_prompt_sha256=sha256(PROPOSAL_PROMPT.encode()).hexdigest(),
                      share_notes=share_notes, decisions=reviewed, mappings=active_mappings) if reviewed else None
    if write:
        memory.last_receipt = receipt
        memory.rulebook = dump_rulebook(saved) if saved else ''
        revision = _store(path, memory)
    counts = len(memory.ledgers), len(memory.returns), len(memory.documents)
    return Generation(FilingRun(run.drafts, (*notices, *run.notices, *issues)), rules, books, counts,
                      revision, tuple(memory.feedback), notes, receipt, tuple(active_mappings), tuple(memory.trials))


def generate_reviewed(home: Path, files: list[tuple[str, bytes]], service, *,
                      share_notes: bool = False, expected: str | None = None) -> Generation:
    """Explicit production action. Even a saved offline rule must be reviewed again."""
    if service is None or not service.api_key.strip() or not service.model.strip():
        raise ValueError('请先配置模型名称和 API Key。')
    return _locked_update(home, files, '', expected, service, share_notes)


def record_feedback(home: Path, revision: str, period: str, line: Line,
                    revised: str, reason: str, scope: str) -> str:
    """Save locally. Long-term feedback is retrieved on the next explicit review."""
    memo = ReviewNotes.correction(period, line.field, line.amount, revised, reason, scope)
    path = home / 'memory.json'
    try:
        with FileLock(str(home / 'memory.lock'), timeout=5):
            memory, current = _read(path)
            if not revision or current != revision:
                raise ValueError('本地资料已经更新，请刷新后重新核对。')
            if memo not in memory.feedback:
                memory.feedback.append(memo)
                memory.notes()
                return _store(path, memory)
            return current
    except Timeout as exc:
        raise ValueError('正在更新企业资料，请稍后重试。') from exc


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
