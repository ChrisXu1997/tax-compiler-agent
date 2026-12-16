"""Explicit, immutable configuration for structured tax-rule reviews."""
from contextlib import contextmanager
from dataclasses import dataclass, field
from ipaddress import ip_address
import json
import logging
import os
from pathlib import Path
import re
from threading import get_ident
from urllib.parse import urlsplit

from dotenv import dotenv_values
import httpx
from openai import APIConnectionError, APIStatusError, OpenAI

from . import rule_compiler
from .prompts import PROPOSAL_PROMPT, PROPOSAL_RESPONSE_FORMAT
from .proposal_types import Proposal, Proposals
from .rule_compiler import Decision

PROJECT_DIR = Path(__file__).resolve().parents[1]
DEFAULT_BASE_URL = 'https://api.openai.com/v1'
_DNS_LABEL = re.compile(r'[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?')


def _valid_url(url: str) -> bool:
    # Check raw text first. urlsplit silently strips some control characters.
    if not isinstance(url, str) or not re.fullmatch(r'[A-Za-z0-9._~:/\[\]-]{1,2048}', url):
        return False
    try:
        parts = urlsplit(url)
        host = parts.hostname
        if not host or parts.port == 0 or parts.scheme not in ('http', 'https'):
            return False
        authority = f'[{host}]' if ':' in host else host
        if parts.port is not None:
            authority += f':{parts.port}'
        if parts.netloc.lower() != authority or any(p in {'.', '..'} for p in parts.path.split('/')):
            return False
    except ValueError:
        return False
    try:
        local = ip_address(host).is_loopback
    except ValueError:
        if len(host) > 253 or not all(_DNS_LABEL.fullmatch(label) for label in host.split('.')):
            return False
        local = host == 'localhost'
    return parts.scheme == 'https' or local


@contextmanager
def _private_request():
    # SDK debug logs can include request bodies, exception details and response headers.
    # Silence only the calling thread and only while handling this request.
    thread = get_ident()
    def other_threads(record):
        return record.thread != thread

    loggers = [logging.getLogger(name) for name in (
        'openai._base_client', 'openai._response', 'openai._legacy_response',
        'httpx', 'httpcore.connection', 'httpcore.http11', 'httpcore.http2',
    )]
    for logger in loggers:
        logger.addFilter(other_threads)
    try:
        yield
    finally:
        for logger in loggers:
            logger.removeFilter(other_threads)


def _failure_message(error: Exception) -> str:
    # The compiler wraps SDK errors in ValueError. Only copy a numeric HTTP status.
    cause = error.__cause__ or error
    if isinstance(cause, APIStatusError) and type(cause.status_code) is int:
        return (f'模型接口返回 HTTP {cause.status_code}。请检查服务地址、密钥、模型名称、'
                '服务额度及严格 JSON Schema 支持。')
    if isinstance(cause, (APIConnectionError, httpx.TransportError)):
        return '无法连接模型服务或请求超时，请检查服务地址与网络。'
    return '模型请求失败或结构化响应无效，请核对模型配置、JSON Schema 支持及返回的栏位与来源。'


def _unique_object(pairs: list[tuple[str, object]]) -> dict:
    # A repeated JSON key would silently replace an earlier field or term value.
    obj = dict(pairs)
    if len(obj) != len(pairs):
        raise ValueError
    return obj


@dataclass(frozen=True)
class ModelService:
    api_key: str = field(repr=False)
    model: str = field(repr=False)
    base_url: str = field(default=DEFAULT_BASE_URL, repr=False)

    def __post_init__(self) -> None:
        if not isinstance(self.api_key, str) or not re.fullmatch(r'[A-Za-z0-9._~+/-]{1,512}={0,2}', self.api_key):
            raise ValueError('OPENAI_API_KEY 不能为空，须为有效的 Bearer 密钥，不能包含空格或控制字符。')
        if (not isinstance(self.model, str) or len(self.model) > 196 or
                not all(re.fullmatch(r'[A-Za-z0-9_][A-Za-z0-9._:+-]*', part) for part in self.model.split('/'))):
            raise ValueError('MODEL_NAME 不能为空，请填写有效的模型标识，长度不超过 196 个字符。')
        if not _valid_url(self.base_url):
            raise ValueError('OPENAI_BASE_URL 须为 HTTPS 地址或本机回环 HTTP 地址，不能含凭证、查询参数或片段。')

    @classmethod
    def from_env(cls) -> 'ModelService':
        names = ('OPENAI_API_KEY', 'MODEL_NAME', 'OPENAI_BASE_URL')
        values = {}
        if not all(name in os.environ for name in names):
            try:
                values = dotenv_values(PROJECT_DIR / '.env', encoding='utf-8-sig', interpolate=False)
            except (OSError, UnicodeError, ValueError):
                values = None
            if values is None:
                raise ValueError('无法读取项目 .env，请检查文件权限及 UTF-8 编码。')
        key, model, url = (os.environ.get(name, values.get(name)) for name in names)
        return cls(key or '', model or '', url if url is not None else DEFAULT_BASE_URL)

    def _explicit_headers(self, request: httpx.Request) -> None:
        # The SDK also imports OPENAI_CUSTOM_HEADERS, organization and project
        # from the process. Do not forward those to a separately chosen endpoint.
        request.headers.clear()
        request.headers.update({
            'Host': request.url.netloc.decode('ascii'),
            'Content-Length': str(len(request.content)),
            'Content-Type': 'application/json',
            'Accept': 'application/json',
            'User-Agent': 'TaxCompiler-Agent',
            'Authorization': f'Bearer {self.api_key}',
        })

    @contextmanager
    def _client(self):
        timeout = httpx.Timeout(rule_compiler.MODEL_TIMEOUT, connect=5.0)
        # Do not let ambient proxies or redirects reroute private ledger data.
        with _private_request(), httpx.Client(
            timeout=timeout, trust_env=False, follow_redirects=False,
            event_hooks={'request': [self._explicit_headers]},
        ) as http:
            with OpenAI(api_key=self.api_key, base_url=self.base_url,
                        timeout=timeout, max_retries=1, http_client=http) as client:
                yield client

    def propose(self, payload: list[dict]) -> dict[str, Proposal]:
        """Request one pre-batched set of ledger rules, scoped to each field's catalog."""
        if not payload:
            return {}
        try:
            content = json.dumps(payload, ensure_ascii=False, allow_nan=False, separators=(',', ':'))
            if (len(payload) > 8 or len(content.encode('utf-8')) > 24000 or
                    self.api_key in content or self.api_key in self.model):
                raise ValueError
            allowed = {}
            for entry in payload:
                name = entry['field']
                if not isinstance(name, str) or not name.strip() or name in allowed:
                    raise ValueError
                allowed[name] = set()
                for account in entry['accounts']:
                    code, sides = account['code'], account['sides']
                    if (not isinstance(code, str) or not code.strip() or not isinstance(sides, list) or
                            any(side not in ('debit', 'credit') for side in sides)):
                        raise ValueError
                    allowed[name].update((code, side) for side in sides)

            with self._client() as client:
                response = client.chat.completions.create(
                    model=self.model, temperature=0.0, response_format=PROPOSAL_RESPONSE_FORMAT,
                    messages=[{'role': 'system', 'content': PROPOSAL_PROMPT},
                              {'role': 'user', 'content': content}],
                )
            choice, = response.choices
            if choice.finish_reason != 'stop' or choice.message.refusal or not choice.message.content:
                raise ValueError
            body = json.loads(choice.message.content, object_pairs_hook=_unique_object)
            parsed = Proposals.model_validate(body, strict=True)
            result = {row.field: row for row in parsed.proposals}
            if len(result) != len(parsed.proposals) or result.keys() != allowed.keys():
                raise ValueError
            for name, row in result.items():
                if (self.api_key in row.explanation or
                        any((term.code, term.side) not in allowed[name] or
                            (term.weight is not None and self.api_key in term.weight) for term in row.terms)):
                    raise ValueError
            return result
        except Exception as exc:
            message = _failure_message(exc)
        raise ValueError(message)

    def review(self, payload: list[dict]) -> dict[str, Decision]:
        """Validate each selection against its own submitted candidates, allowing abstention."""
        if not payload:
            return {}
        try:
            allowed = {}
            for entry in payload:
                name = entry['field']
                ids = [candidate['id'] for candidate in entry['candidates']]
                if (not isinstance(name, str) or not name.strip() or name in allowed or
                        any(not isinstance(i, str) or not i.strip() for i in ids) or len(set(ids)) != len(ids)):
                    raise ValueError
                allowed[name] = set(ids)
            with self._client() as client:
                decisions = rule_compiler._review_all(payload, client, self.model)
            if decisions.keys() != allowed.keys():
                raise ValueError
            for name, decision in decisions.items():
                if (not isinstance(decision, Decision) or decision.field != name or
                        (decision.candidate_id is not None and decision.candidate_id not in allowed[name]) or
                        not decision.explanation.strip() or self.api_key in decision.explanation):
                    raise ValueError
            return decisions
        except Exception as exc:
            message = _failure_message(exc)
        # Raise outside the handler so errors have neither a raw cause nor a hidden context.
        raise ValueError(message)

    def verify(self) -> None:
        """Exercise the same structured endpoint using only a synthetic field."""
        self.review([{'field': 'probe', 'tax': 'test', 'label': '连接测试', 'candidates': [{'id': 'c1'}]}])
