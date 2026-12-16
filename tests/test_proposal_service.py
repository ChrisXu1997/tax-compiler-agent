"""Exercise rule proposals with an in-memory SDK double."""
from decimal import localcontext
import json
import logging
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from core import prompts
from core.model_service import ModelService

KEY = 'synthetic-proposal-token'
PRIVATE = 'private-ledger-note'


def entry(field, code='X17'):
    return dict(field=field, label='经营收入', tax='test', history={'periods': ['2025-01']},
                accounts=[dict(code=code, name='线上收入', path=['收入'], sides=['credit']),
                          dict(code='Y89', name='退回', path=['收入'], sides=['debit', 'credit'])],
                notes=[dict(ref='note-1', text=PRIVATE)])


def term(code='X17', side='credit', weight='1'):
    return dict(code=code, side=side, weight=weight)


def proposal(field='sales', *terms):
    return dict(field=field, terms=list(terms), explanation='根据归集口径扣除退回。')


class ProposalServiceTests(unittest.TestCase):
    def setUp(self):
        self.service = ModelService(KEY, 'synthetic-model')
        self.http = self.enterContext(patch('core.model_service.httpx.Client'))
        self.sdk = self.enterContext(patch('core.model_service.OpenAI'))
        self.create = self.sdk.return_value.__enter__.return_value.chat.completions.create
        self.message = SimpleNamespace(refusal=None, content='')
        self.choice = SimpleNamespace(finish_reason='stop', message=self.message)
        self.create.return_value = SimpleNamespace(choices=[self.choice])

    def reply(self, *rows):
        self.message.content = json.dumps(dict(proposals=list(rows)))

    def test_single_round_per_field_and_abstention(self):
        rows = [proposal('sales', term(), term('Y89', 'debit', '-0.125')),
                proposal('other', term('A', weight=None)), proposal('unclear')]
        payload = [entry('sales'), entry('other', 'A'), entry('unclear')]
        self.reply(*reversed(rows))
        result = self.service.propose(payload)
        from core.proposal_types import Proposal
        self.assertEqual(result, {row['field']: Proposal(**row) for row in rows})
        self.create.assert_called_once()
        request = self.create.call_args.kwargs
        self.assertEqual(request['model'], self.service.model)
        self.assertEqual(request['temperature'], 0)
        system, user = request['messages']
        self.assertEqual(system, {'role': 'system', 'content': prompts.PROPOSAL_PROMPT})
        self.assertNotEqual(system['content'], prompts.SYSTEM_PROMPT)
        self.assertEqual(user['role'], 'user')
        self.assertEqual(json.loads(user['content']), payload)
        self.assertNotIn(KEY, json.dumps(request))
        fmt = request['response_format']
        self.assertEqual(fmt['type'], 'json_schema')
        schema = fmt['json_schema']
        self.assertIs(schema['strict'], True)
        root = schema['schema']
        row = root['properties']['proposals']['items']
        item = row['properties']['terms']['items']
        for obj, keys in [(root, {'proposals'}), (row, {'field', 'terms', 'explanation'}),
                          (item, {'code', 'side', 'weight'})]:
            self.assertFalse(obj['additionalProperties'])
            self.assertEqual(set(obj['required']), keys)
            self.assertEqual(set(obj['properties']), keys)
        self.assertEqual(set(item['properties']['side']['enum']), {'debit', 'credit'})
        self.assertEqual(set(item['properties']['weight']['type']), {'string', 'null'})

    def test_discovery_prompt_explains_masked_trends_and_stage_limits(self):
        row = entry('custom_1', 'masked_1')
        row['history'] = dict(periods=['2025-01', '2025-02', '2025-03', '2025-04'], changes='↑↓=',
                              distinct_values=3, stage='分组筛选可能相关的来源，待合并后判断')
        row['accounts'] = [dict(row['accounts'][0], changes={'credit': '↑↓='}, name='***收入')]
        self.reply(proposal('custom_1'))
        self.service.propose([row])
        system, user = self.create.call_args.kwargs['messages']
        self.assertEqual(json.loads(user['content']), [row])
        prompt = system['content']
        for marker in ('history.changes', 'accounts[*].changes', '相邻', '↑', '↓', '=', 'history.stage',
                       '分组筛选', '合并', '无历史', '脱敏', '企业名', '科目编码'):
            self.assertIn(marker, prompt)
        self.assertRegex(prompt, r'无历史[^。]*不得[^。]*null')
        self.assertRegex(prompt, r'不得猜[^。]*')

    def test_review_prompt_distinguishes_missing_null_and_marked_company_proposals(self):
        rows = [dict(field='a', tax='test', candidates=[{'id': 'c1'}, {'id': 'c2'}], company_proposal='c2'),
                dict(field='b', tax='test', candidates=[{'id': 'c1'}], company_proposal=None),
                dict(field='c', tax='test', candidates=[{'id': 'c1'}])]
        decisions = [dict(field=field, candidate_id=choice, confidence=0.5, explanation='复核来源。')
                     for field, choice in [('a', 'c2'), ('b', None), ('c', 'c1')]]
        self.message.content = json.dumps({'decisions': decisions})
        self.service.review(rows)
        system, user = self.create.call_args.kwargs['messages']
        self.assertEqual(json.loads(user['content']), rows)
        prompt = system['content']
        self.assertEqual(prompt, prompts.SYSTEM_PROMPT)
        self.assertRegex(prompt, r'company_proposal[^。]*主动提取')
        self.assertRegex(prompt, r'candidate_id 只能[^。]*company_proposal[^。]*或 null')
        self.assertRegex(prompt, r'company_proposal 为 null[^。]*必须[^。]*null')
        self.assertRegex(prompt, r'旧候选[^。]*仅[^。]*歧义')
        self.assertIn('未提供 company_proposal', prompt)

    def test_empty_batch_and_invalid_request_never_call_sdk(self):
        self.assertEqual(self.service.propose([]), {})
        for payload in [[entry('a')] * 2, [entry(' ')], [entry('a', '')], [entry('a', KEY)],
                        [dict(entry('a'), label=KEY)], [dict(entry('a'), accounts=[dict(code='A', sides='debit')])]]:
            with self.subTest(payload=payload), self.assertRaises(ValueError):
                self.service.propose(payload)
        self.sdk.assert_not_called()

    def test_each_field_has_its_own_account_and_direction_scope(self):
        other = proposal('other', term('A'))
        for rows in [[], [other], [other, other], [proposal('extra'), other],
                     [proposal('sales', term('A')), other], [proposal('sales', term(side='debit')), other],
                     [proposal('sales', term('UNKNOWN')), other]]:
            with self.subTest(rows=rows), self.assertRaises(ValueError):
                self.reply(*rows)
                self.service.propose([entry('sales'), entry('other', 'A')])

    def test_invalid_or_private_response_does_not_escape(self):
        for row in [dict(proposal(), explanation=PRIVATE + KEY), dict(proposal(), explanation='  '),
                    dict(proposal(), amount=PRIVATE), proposal('sales', term(weight=1)),
                    proposal('sales', dict(code='X17', side='credit'))]:
            self.reply(row)
            with self.subTest(row=row), self.assertRaises(ValueError) as error:
                self.service.propose([entry('sales')])
            self.assertIsNone(error.exception.__cause__)
            self.assertIsNone(error.exception.__context__)
            self.assertNotIn(KEY, str(error.exception))
            self.assertNotIn(PRIVATE, str(error.exception))

    def test_unusable_sdk_response(self):
        self.reply(proposal())
        valid = self.message.content
        for finish, refusal, content in [('length', None, valid), ('stop', PRIVATE, valid),
                                         ('stop', None, ''), ('stop', None, '{'), ('stop', None, '[]')]:
            self.choice.finish_reason = finish
            self.message.refusal = refusal
            self.message.content = content
            with self.subTest(finish=finish, refusal=refusal, content=content), self.assertRaises(ValueError):
                self.service.propose([entry('sales')])
        self.create.return_value.choices = []
        with self.assertRaises(ValueError):
            self.service.propose([entry('sales')])

    def test_batch_limits_and_no_key_in_model_identifier(self):
        with self.assertRaises(ValueError):
            self.service.propose([entry(str(i)) for i in range(9)])
        with self.assertRaises(ValueError):
            self.service.propose([dict(entry('sales'), label='字' * 8000)])
        self.reply(proposal())
        with self.assertRaises(ValueError):
            ModelService(KEY, 'org/' + KEY).propose([entry('sales')])
        self.sdk.assert_not_called()

    def test_ambiguous_duplicate_json_members_are_rejected(self):
        self.reply(proposal())
        self.message.content = self.message.content.replace('"field":', '"field":"other", "field":')
        with self.assertRaises(ValueError):
            self.service.propose([entry('sales')])

    def test_private_transport_and_exception(self):
        def fail(**kwargs):
            logging.getLogger('openai._base_client').debug(KEY + PRIVATE)
            raise RuntimeError(KEY + PRIVATE)

        self.create.side_effect = fail
        with self.assertLogs(level='DEBUG') as logs:
            logging.info('capture')
            with self.assertRaises(ValueError) as error:
                self.service.propose([entry('sales')])
        options = self.http.call_args.kwargs
        self.assertFalse(options['trust_env'])
        self.assertFalse(options['follow_redirects'])
        self.assertEqual(options['event_hooks']['request'], [self.service._explicit_headers])
        self.assertIsNone(error.exception.__cause__)
        self.assertIsNone(error.exception.__context__)
        for value in (KEY, PRIVATE):
            self.assertNotIn(value, str(error.exception) + str(logs.output))


class ProposalTypeTests(unittest.TestCase):
    def test_decimal_strings_are_exact_and_required(self):
        from core.proposal_types import Term
        for value in [None, '1', '-1.000000', '0.000001', '-0.05']:
            self.assertEqual(Term(**term(weight=value)).weight, value)
        for value in [True, 1, 0.5, '', '0', '-0.000000', '1.000001', '-2', '0.1000000', '1e-2',
                      '10%', '0,1', ' 1', '1\n', 'NaN', 'Infinity', '０.５']:
            with self.subTest(value=value), self.assertRaises(ValueError):
                Term(**term(weight=value))
        for kwargs in [dict(code='A', side='debit'), term(side='other'), term(' '), dict(term(), amount=10)]:
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                Term(**kwargs)

    def test_decimal_range_is_independent_of_callers_precision(self):
        from core.proposal_types import Term
        with localcontext() as ctx:
            ctx.prec = 3
            with self.assertRaises(ValueError):
                Term(**term(weight='1.000001'))

    def test_term_sets_and_explanation(self):
        from core.proposal_types import Proposal
        eight = [term(str(i)) for i in range(8)]
        unknown = [term(weight=None), term(side='debit', weight=None)]
        for terms in [[], eight, unknown, unknown[:1]]:
            self.assertEqual(len(Proposal(field='a', terms=terms, explanation='合' * 240).terms), len(terms))
        for terms in [eight + [term()], [term(), term(weight='-1')], [*unknown, term('B', weight=None)],
                      [term(), term('B', weight=None)]]:
            with self.subTest(terms=terms), self.assertRaises(ValueError):
                Proposal(field='a', terms=terms, explanation='测试')
        for reason in ['', '  ', '合' * 241]:
            with self.subTest(reason=reason), self.assertRaises(ValueError):
                Proposal(field='a', terms=[], explanation=reason)
