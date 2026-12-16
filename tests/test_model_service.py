"""Exercise the real SDK against a loopback-only, synthetic chat endpoint."""
from contextlib import contextmanager
from dataclasses import FrozenInstanceError
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import logging
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
import unittest
from unittest.mock import patch

from core.model_service import ModelService
from core.rule_compiler import Decision

KEY = 'synthetic-token-for-loopback'
MODEL = 'local/testing:7b'
PRIVATE = 'synthetic-ledger-data'
PAYLOAD = [{'tax': 'test', 'field': 'one', 'candidates': [{'id': 'c1'}], 'label': PRIVATE}]


def example_proposals(entries):
    """Synthetic model fixture exclusively for the five-quarter examples."""
    from core.proposal_types import Proposal, Term
    result = {}
    for row in entries:
        field = row['field']
        choices = {account['code'] for account in row['accounts']}
        if field == 'stamp_goods_base' and {'1001', '6001'} <= choices:
            terms = [Term(code='1001', side='debit', weight=None), Term(code='6001', side='credit', weight=None)]
        elif field.startswith('custom_') and '6602.04' in choices:
            terms = [Term(code='6602.04', side='debit', weight='1')]
        elif field in {'stamp_goods_base', 'vat_goods_sales', 'vat_service_sales'} and '6001.01' in choices:
            terms = [Term(code='6001.01', side='credit', weight=None)]
        else:
            terms = []
        result[field] = Proposal(field=field, terms=terms, explanation='合成账套业务来源，请核实分摊。')
    return result


@contextmanager
def endpoint(status=200, change=None, *, redirect=False):
    requests = []

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def do_POST(self):
            body = json.loads(self.rfile.read(int(self.headers['Content-Length'])))
            requests.append((self.path, self.headers, body))
            entries = json.loads(body['messages'][-1]['content'])
            decisions = [dict(field=row['field'], candidate_id='c1', confidence=0.6, explanation='测试结果')
                         for row in entries]
            if change:
                change(decisions)
            if body['response_format']['json_schema']['name'] == 'tax_rule_proposals':
                text = json.dumps({'proposals': [v.model_dump() for v in example_proposals(entries).values()]})
            else:
                text = json.dumps({'decisions': decisions})
            response = {'choices': [{'index': 0, 'finish_reason': 'stop',
                                     'message': {'role': 'assistant', 'content': text}}]}
            if status != 200:
                response = {'error': {'message': KEY + PRIVATE}}
            data = json.dumps(response).encode()
            self.send_response(status)
            if redirect and self.path.endswith('/chat/completions'):
                self.send_header('Location', '/unexpected')
            self.send_header('Content-Type', 'application/json')
            self.send_header('Content-Length', str(len(data)))
            self.send_header('X-Request-Id', KEY)
            self.end_headers()
            self.wfile.write(data)

    with ThreadingHTTPServer(('127.0.0.1', 0), Handler) as server:
        worker = Thread(target=server.serve_forever, kwargs={'poll_interval': 0.02}, daemon=True)
        worker.start()
        try:
            yield ModelService(KEY, MODEL, f'http://127.0.0.1:{server.server_port}/v1'), requests
        finally:
            server.shutdown()
            worker.join(timeout=3)


class ModelConfigTests(unittest.TestCase):
    def test_frozen_defaults_and_safe_repr(self):
        config = ModelService(KEY, MODEL)
        self.assertEqual(config.base_url, 'https://api.openai.com/v1')
        self.assertNotIn(KEY, repr(config))
        with self.assertRaises(FrozenInstanceError):
            config.api_key = 'different'

    def test_url_policy(self):
        for url in ['https://example.invalid/v1/', 'http://localhost:8080/v1',
                    'http://[::1]:11434/v1', 'http://127.0.0.2:8000']:
            with self.subTest(url=url):
                ModelService(KEY, MODEL, url)
        for url in [None, '', 'ftp://localhost', 'http://example.invalid', 'http://192.168.0.1',
                    'http://localhost.example.invalid', 'https://user:pass@example.invalid',
                    'http://127.0.0.1@outside.invalid', 'https://example.invalid?key=' + KEY,
                    'http://localhost/#anything', 'https:///v1', 'https://[::1', 'http://127.0.0.1:0',
                    'http://127.0.0.1:65536', 'http://localhost:\n80', 'http://[::1]outside.invalid',
                    'https://example.invalid\\@localhost', 'http://localhost:abc', 'https://bad host']:
            with self.subTest(url=url), self.assertRaises(ValueError) as error:
                ModelService(KEY, MODEL, url)
            self.assertNotIn(KEY, str(error.exception))

    def test_key_and_model_validation(self):
        for value in [None, 1, '', ' ', ' token', 'token ', 'bad key', 'x\r\nX: y', 'bad\x00',
                      '秘密', 'x' * 1025, 'x?query', 'x#fragment']:
            with self.subTest(value=value), self.assertRaises(ValueError):
                ModelService(value, MODEL)
            with self.subTest(value=value), self.assertRaises(ValueError):
                ModelService(KEY, value)
        for model in ['../model', 'org/../model', 'https://example.invalid', 'm' * 197]:
            with self.assertRaises(ValueError):
                ModelService(KEY, model)

    def test_project_env_precedence_and_no_mutation(self):
        with TemporaryDirectory() as directory, patch('core.model_service.PROJECT_DIR', Path(directory)), \
                patch.dict(os.environ, {'MODEL_NAME': MODEL}, clear=True):
            with self.assertRaisesRegex(ValueError, 'OPENAI_API_KEY'):
                ModelService.from_env()
            path = Path(directory) / '.env'
            path.write_text(f'OPENAI_API_KEY={KEY}\nMODEL_NAME=ignored\nOPENAI_BASE_URL=http://localhost:9999/v1\n',
                            encoding='utf-8')
            before = dict(os.environ)
            self.assertEqual(ModelService.from_env(), ModelService(KEY, MODEL, 'http://localhost:9999/v1'))
            self.assertEqual(dict(os.environ), before)
            os.environ['OPENAI_API_KEY'] = ''
            with self.assertRaises(ValueError):
                ModelService.from_env()
            path.write_bytes(b'\xff\xff')
            del os.environ['OPENAI_API_KEY']
            with self.assertRaisesRegex(ValueError, 'env') as error:
                ModelService.from_env()
            self.assertIsNone(error.exception.__context__)


class ModelTransportTests(unittest.TestCase):
    def setUp(self):
        env = patch.dict(os.environ, {
            'OPENAI_API_KEY': 'wrong', 'MODEL_NAME': 'wrong', 'OPENAI_BASE_URL': 'http://127.0.0.1:1',
            'OPENAI_CUSTOM_HEADERS': '', 'OPENAI_ORG_ID': '', 'OPENAI_PROJECT_ID': '',
            'OPENAI_ADMIN_KEY': '', 'OPENAI_WEBHOOK_SECRET': '',
        })
        env.start()
        self.addCleanup(env.stop)

    def test_ambient_credentials_are_not_sent_to_local_endpoint(self):
        with patch.dict(os.environ, {
            'OPENAI_CUSTOM_HEADERS': 'Authorization: Bearer wrong\nX-Account: other-service',
            'OPENAI_ORG_ID': 'other-company', 'OPENAI_PROJECT_ID': 'other-project',
        }), endpoint() as (service, requests):
            service.verify()
        _, headers, _ = requests[0]
        self.assertEqual(headers['Authorization'], 'Bearer ' + KEY)
        for header in ('OpenAI-Organization', 'OpenAI-Project', 'X-Account'):
            self.assertNotIn(header, headers)

    def test_real_sdk_explicit_config_and_no_data_probe(self):
        with endpoint() as (service, requests):
            self.assertIsNone(service.verify())
            result = service.review(PAYLOAD)
        self.assertEqual(len(requests), 2)
        self.assertNotIn(PRIVATE, json.dumps(requests[0][2]))
        self.assertEqual(len(json.loads(requests[0][2]['messages'][1]['content'])), 1)
        self.assertIsInstance(result['one'], Decision)
        self.assertEqual(result['one'].candidate_id, 'c1')
        for path, headers, body in requests:
            self.assertEqual(path, '/v1/chat/completions')
            self.assertEqual(headers['Authorization'], 'Bearer ' + KEY)
            self.assertEqual(body['model'], MODEL)
            self.assertNotIn(KEY, json.dumps(body))
            self.assertTrue(body['response_format']['json_schema']['strict'])

    def test_abstention_and_per_field_candidate_scope(self):
        with endpoint(change=lambda rows: rows[0].update(candidate_id=None)) as (service, _):
            self.assertIsNone(service.review(PAYLOAD)['one'].candidate_id)
        with endpoint() as (service, _), self.assertRaises(ValueError):
            service.review(PAYLOAD + [{'field': 'two', 'tax': 'other', 'candidates': [{'id': 'c2'}]}])

    def test_invalid_outputs_and_duplicate_request_fields(self):
        for change in [lambda rows: rows.clear(), lambda rows: rows.append(rows[0]),
                       lambda rows: rows[0].update(confidence=2), lambda rows: rows[0].update(field='bad'),
                       lambda rows: rows[0].update(explanation=KEY), lambda rows: rows[0].update(explanation='  '),
                       lambda rows: rows[0].update(candidate_id='unknown')]:
            with self.subTest(change=change), endpoint(change=change) as (service, _), self.assertRaises(ValueError) as err:
                service.verify()
            self.assertNotIn(KEY, str(err.exception))
            self.assertIsNone(err.exception.__context__)
        with endpoint() as (service, requests), self.assertRaises(ValueError):
            service.review(PAYLOAD * 2)
        self.assertFalse(requests)

    def test_retries_redirect_and_log_privacy(self):
        for status, count in [(401, 1), (503, 2), (307, 1)]:
            with self.subTest(status=status), endpoint(status, redirect=True) as (service, requests), \
                    self.assertLogs(level=logging.DEBUG) as logs:
                logging.info('log capture is active')
                with self.assertRaisesRegex(ValueError, str(status)) as error:
                    service.review(PAYLOAD)
            self.assertEqual(len(requests), count)
            self.assertIsNone(error.exception.__cause__)
            self.assertIsNone(error.exception.__context__)
            for sensitive in (KEY, PRIVATE):
                self.assertNotIn(sensitive, str(error.exception) + '\n'.join(logs.output))

    def test_connection_error_and_unexpected_failure_do_not_escape(self):
        with endpoint() as (service, _):
            pass
        with self.assertRaisesRegex(ValueError, '连接|超时') as disconnected:
            service.verify()
        self.assertIsNone(disconnected.exception.__context__)
        with patch('core.model_service.OpenAI', side_effect=RuntimeError(KEY + PRIVATE)), \
                self.assertRaises(ValueError) as error:
            service.verify()
        self.assertNotIn(KEY, str(error.exception))
        self.assertIsNone(error.exception.__context__)
