"""Local, compilation-scoped retrieval from plain-text accounting notes."""

from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path
import re
from unicodedata import normalize

from decimal import Decimal

from .schema import ACCOUNT_PATTERN, PERIOD_PATTERN, FieldSpec, parse_amount

MAX_DOCUMENTS = 8
MAX_BYTES = 128 * 1024
MAX_HITS = 2
MAX_CHARS = 180
TOPICS = ('买卖合同', '租赁合同', '货物', '服务', '进项', '销项', '留抵', '预缴', '专用发票', '转出', '减免', '已缴')
IDENTIFIERS = re.compile(r'(?<![\w.+-])[\w.+-]+@[\w.-]+|[A-Za-z0-9]{15,}|\d{11,}')
FIELD_KEY = re.compile(r'(?<![a-z0-9_])(?:vat|stamp)_[a-z0-9_]+')


@dataclass(frozen=True)
class ReviewNotes:
    lines: tuple[tuple[str, str], ...] = ()

    @staticmethod
    def correction(period: str, field: str, original: Decimal | None, revised: str, reason: str, scope: str) -> str:
        reason = ' '.join(reason.split())
        if scope not in {'仅当期', '长期建议'} or not 1 <= len(reason) <= 120:
            raise ValueError('请确认适用范围并填写 1 至 120 字的修改原因。')
        before = f'{original:.2f}' if original is not None else '待补核'
        return (f'[仅当期] {period} {field} 草稿 {before} 元，复核 {parse_amount(revised):.2f} 元。\n'
                f'[{scope}] {field} {period} {reason}\n')

    @classmethod
    def parse(cls, documents: Iterable[tuple[str, bytes]]) -> 'ReviewNotes':
        size = 0
        lines = {}
        for number, (name, data) in enumerate(documents, 1):
            size += len(data)
            if number > MAX_DOCUMENTS or size > MAX_BYTES:
                raise ValueError('历史笔记最多 8 份，合计不超过 128 KiB。')
            if Path(name).suffix.lower() not in {'.txt', '.md'}:
                raise ValueError('历史笔记仅支持 TXT 和 Markdown 文件。')
            try:
                text = normalize('NFKC', data.decode('utf-8-sig'))
            except UnicodeDecodeError as exc:
                raise ValueError(f'历史笔记 D{number} 请另存为 UTF-8 文本。') from exc
            if not text.strip() or '\x00' in text:
                raise ValueError(f'历史笔记 D{number} 为空或含二进制数据。')
            if '# 人工复核与红线预警底稿' in text and '规则 SHA-256' in text:
                raise ValueError(f'历史笔记 D{number} 含系统生成的复核底稿，请单独导入人工记录。')
            for index, line in enumerate(text.splitlines(), 1):
                clean = ' '.join(line.split())
                if clean and not clean.startswith('[仅当期]'):
                    lines.setdefault(clean, f'D{number}-L{index}')
        return cls(tuple((ref, line) for line, ref in lines.items()))

    def account_habit(self, spec: FieldSpec) -> tuple[str, str] | None:
        """Return a source reference and code only for consistent, whole-line instructions."""
        if not self.lines:
            return None
        field = rf'(?:{re.escape(spec.label)}|{re.escape(spec.key)})'
        directive = re.compile(
            rf'(?:{field}|\[长期建议\] {field}(?: {PERIOD_PATTERN})?)'
            rf' *(?:: *)?取科目 *({ACCOUNT_PATTERN})[。.]?'
        )
        selected = None
        # Search the full lines, not clipped or top-ranked snippets. Any unclear
        # account instruction for this field vetoes an otherwise valid choice.
        for ref, text in self.lines:
            if spec.label not in text and spec.key not in text:
                continue
            if not re.search(rf'科目|取数|不|勿|禁止|停用|作废|撤销|取消|弃用|改用|{ACCOUNT_PATTERN}', text):
                continue
            match = directive.fullmatch(text)
            if not match or (selected and selected[1] != match[1]):
                return None
            if selected is None:
                selected = ref, match[1]
        return selected

    def search(self, spec: FieldSpec, sources: Iterable[str]) -> list[dict[str, str]]:
        if not self.lines:
            return []
        terms = {spec.label.lower(): 80}
        for topic in TOPICS:
            if topic in spec.label:
                terms[topic] = 20
        for source in sources:
            code, _, label = source.partition(' · ')[0].partition(' ')
            if label and len(code) >= 4:
                terms[code.lower()] = 35
            if len(label) >= 4:
                terms[label.lower()] = 12
        ranked = []
        for ref, text in self.lines:
            line = text.lower()
            keys = FIELD_KEY.findall(line)
            if keys and spec.key not in keys:
                continue
            if not keys and any(tax in line and tax != spec.tax for tax in ('增值税', '印花税')):
                continue
            matches = [(weight, line.index(term)) for term, weight in terms.items() if term in line]
            if keys:
                matches.append((250, line.index(spec.key)))
            if not matches:
                continue
            _, position = max(matches)
            start = max(0, position - 48)
            # Mask identifiers before clipping, including ones that cross the snippet boundary.
            masked = IDENTIFIERS.sub(lambda m: '*' * len(m[0]), text)
            ranked.append((sum(weight for weight, _ in matches), ref, masked[start:start + MAX_CHARS]))
        ranked.sort(key=lambda hit: -hit[0])
        return [{'ref': ref, 'text': text} for _, ref, text in ranked[:MAX_HITS]]
