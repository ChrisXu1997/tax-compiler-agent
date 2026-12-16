"""Mask free text and long account IDs on a copy of the model review request."""
from copy import deepcopy
import re

from .review_notes import IDENTIFIERS


_ACCOUNT = re.compile(r'a_(\d+(?:_\d+)*)_(debit|credit)')
_NUMBER = re.compile(r'\d+(?:[.．]\d+)?\s*[%％]|\d+(?:[.,，．]\d+)*')
_WEIGHT = re.compile(r'\s*(?:[×*xX]|(?:科目|借方|贷方)\s*的)\s*[+-]?\d+(?:[.．]\d+)?\s*[%％]')
_DIRECTIVE = re.compile(r'科目(?:编码|代码)?\s*[:：]?\s*$')
_AMOUNT = re.compile(r'(?:金额|余额|税额|发生额|人民币|[￥¥$])\s*[:：]?\s*[+-]?\s*$')
_UNIT = re.compile(r'\s*(?:[亿万千百]?元|圆|块|人民币)')


def redact_note(text: str, known: set[str]) -> str:
    """Mask numeric free text after the caller removes names and private identifiers."""
    def replace(match):
        number = match[0]
        if number.endswith(('%', '％')):
            return number
        # A balance can equal a valid account code. Require an explicit instruction.
        if number in known:
            before = text[:match.start()]
            if _AMOUNT.search(before) or _UNIT.match(text, match.end()):
                return '***'
            if _WEIGHT.match(text, match.end()) or _DIRECTIVE.search(before):
                return number
        return '***'

    return _NUMBER.sub(replace, text)


def sanitize_review(payload: list[dict], names: set[str]) -> list[dict]:
    """Retain candidate and decision IDs, exact formula weights and backtest summaries."""
    result = deepcopy(payload)
    names = sorted(filter(None, names), key=len, reverse=True)
    private = re.compile('|'.join(map(re.escape, names))) if names else None
    aliases = {}

    def redact(text: str, known: set[str] | None = None) -> str:
        if private:
            text = private.sub('***', text)
        return redact_note(IDENTIFIERS.sub('***', text), known or set())

    for row in result:
        known = set()
        for key in ('label', 'tax'):
            if key in row:
                row[key] = redact(row[key])
        for candidate in row['candidates']:
            refs, sources = {}, {}
            for ref, label in candidate['sources'].items():
                if account := _ACCOUNT.fullmatch(ref):
                    code = account[1].replace('_', '.')
                    if IDENTIFIERS.search(code):
                        alias = aliases.setdefault(code, f'masked{len(aliases) + 1}')
                        refs[ref] = f'a_{alias}_{account[2]}'
                    else:
                        known.add(code)
                        if label.startswith(code + ' '):
                            sources[ref] = code + redact(label[len(code):])
                            continue
                sources[refs.get(ref, ref)] = redact(label)
            candidate['sources'] = sources
            if refs:
                candidate['formula'] = re.sub(r'\b\w+\b', lambda m: refs.get(m[0], m[0]), candidate['formula'])
        for note in row.get('notes', ()):
            note['text'] = redact(note['text'], known)
    return result
