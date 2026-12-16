"""Semantic review with synthetic accounts and a local model double."""
from decimal import Decimal
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import cli
from core import rule_compiler
from core.filing_workflow import compile_company_rules
from core.schema import Account, Ledger, Return, money
from core.taxpayer import taxpayer_fingerprint
from core.workspace import dump_rulebook, parse_rulebook
from mock_data_generator import TRAINING_PERIODS, generate_mock_data, ledger_path, return_path

BASE = 'stamp_goods_base'
DUE = 'stamp_goods_due'
COMPANY = taxpayer_fingerprint('91310000000000001A')


class LearningTests(unittest.TestCase):
    def setUp(self):
        self.ledgers, self.returns = [], []
        for i, amount in enumerate((40000, 63000, 55000, 92000), 1):
            period = f'2025Q{i}'
            accounts = {code: Account(code, '主营业务收入', Decimal(0), Decimal(amount))
                        for code in ('6001.01', '6001.02')}
            self.ledgers.append(Ledger(period, accounts, taxpayer=COMPANY))
            self.returns.append(Return(period, {BASE: Decimal(amount), DUE: money(amount * Decimal('0.0003'))},
                                       taxpayer=COMPANY))
        self.first = compile_company_rules(self.ledgers, self.returns, offline=True)
        self.choice = 'c1'

    def respond(self, **request):
        self.system, self.payload = (m['content'] for m in request['messages'])
        self.entries = {item['field']: item for item in json.loads(self.payload)}
        decisions = [{'field': field, 'confidence': 0.95, 'candidate_id': self.choice if field == BASE else 'c1',
                      'explanation': '核对合同与收入明细。'} for field in self.entries]
        message = SimpleNamespace(refusal=None, content=json.dumps({'decisions': decisions}))
        return SimpleNamespace(choices=[SimpleNamespace(message=message, finish_reason='stop')])

    def online(self, **kwargs):
        with patch('core.rule_compiler.OpenAI') as sdk, patch.dict('os.environ', {
            'MODEL_NAME': 'mock-model', 'OPENAI_API_KEY': 'test-only',
        }):
            sdk.return_value.__enter__.return_value.chat.completions.create.side_effect = self.respond
            return compile_company_rules(self.ledgers, self.returns, offline=False, **kwargs)

    def notes(self, text):
        self.assertTrue(hasattr(rule_compiler, 'ReviewNotes'), '缺少历史笔记检索入口')
        return rule_compiler.ReviewNotes.parse([('内部文件名.md', text.encode())])

    def test_prompt_and_numeric_evidence(self):
        self.online()
        self.assertIn('历史笔记', self.system)
        self.assertIn('candidate_id', self.system)
        entry = self.entries[BASE]
        self.assertEqual(entry['history']['periods'], list(TRAINING_PERIODS))
        self.assertEqual(entry['history']['distinct_values'], 4)
        self.assertEqual(entry['candidates'][0]['errors_cents'], [0]*4)
        self.assertNotIn('40000', self.payload)
        self.assertNotIn(COMPANY, self.payload)

    def test_previous_rule_matched_by_formula_without_transmitting_old_data(self):
        self.first[0].rules[0].explanation = '旧私密解释'
        result, = self.online(previous=self.first)
        self.assertIn('previous', self.entries[BASE])
        self.assertEqual(self.entries[BASE]['previous']['candidate_id'], 'c1')
        self.assertNotIn('旧私密解释', self.payload)
        self.assertIn('沿用', result.rules[0].explanation)
        self.assertLessEqual(result.rules[0].confidence, 0.7)
        self.choice = 'c2'
        with self.assertRaisesRegex(ValueError, '复核'):
            self.online(previous=self.first)

    def test_offline_reuses_previous_nonfirst_verified_formula(self):
        self.choice = 'c2'
        previous = self.online()
        current, = compile_company_rules(self.ledgers, self.returns, offline=True, previous=previous)
        self.assertEqual(current.rules[0].formula, previous[0].rules[0].formula)
        self.assertNotIn('排序第一项', current.rules[0].explanation)

    def test_model_abstention_cannot_drop_verified_previous_formula(self):
        self.choice = None
        with self.assertRaisesRegex(ValueError, '旧规则'):
            self.online(previous=self.first)

    def test_unidentified_and_mismatched_companies(self):
        prior = self.first[0].model_copy(update={'taxpayer': None})
        self.online(previous=(prior,))
        self.assertNotIn('previous', self.entries[BASE])
        other = prior.model_copy(update={'taxpayer': 'b'*64})
        with self.assertRaisesRegex(ValueError, '纳税人识别号'):
            self.online(previous=(other,))

    def test_local_and_opt_in_snippets(self):
        text = '其他事项请参阅原稿\n买卖合同计税依据需剔除单列税款 91310000000000001A\n增值税进项另核'
        notes = self.notes(text)
        self.online(notes=notes)
        self.assertNotIn('单列税款', self.payload)
        local = compile_company_rules(self.ledgers, self.returns, offline=True, notes=notes)
        stored, = parse_rulebook(dump_rulebook(local).encode())
        self.assertIn('D1-L2', stored.rules[0].explanation)
        self.assertNotIn('单列税款', dump_rulebook(local))
        self.online(notes=notes, share_notes=True)
        hits = self.entries[BASE]['notes']
        self.assertEqual(len(hits), 1)
        self.assertIn('单列税款', hits[0]['text'])
        self.assertEqual(hits[0]['ref'], 'D1-L2')
        for secret in ('其他事项', '内部文件名', '增值税进项', '91310000000000001A'):
            self.assertNotIn(secret, self.payload)

    def test_rank_dedup_and_limits(self):
        notes = self.notes('6001.01 合同\n6001.01 合同\n买卖合同计税依据 甲\n买卖合同计税依据 乙\nstamp_goods_base 专用')
        self.online(notes=notes, share_notes=True)
        hits = self.entries[BASE]['notes']
        self.assertEqual(len(hits), 2)
        self.assertEqual(hits[0]['ref'], 'D1-L5')
        with self.assertRaises(ValueError):
            self.notes('甲'*70000)
        for name, data in [('p.pdf', b'abc'), ('p.txt', b'\xff'), ('p.md', b'\0'), ('p.md', b' ')]:
            with self.assertRaises(ValueError):
                type(notes).parse([(name, data)])
        with self.assertRaises(ValueError):
            compile_company_rules(self.ledgers, self.returns, offline=True, notes=notes, share_notes=True)

    def test_batches_keep_fields_whole_and_validate_each_response(self):
        self.assertTrue(hasattr(rule_compiler, '_review_batches'))
        entries = [{'field': f'f{i}', 'tax': '增值税', 'candidates': [{'id': 'c1'}]} for i in range(10)]
        entries.append({'field': 'extra', 'tax': '印花税', 'candidates': [{'id': 'c1'}]})
        batches = list(rule_compiler._review_batches(entries))
        self.assertGreaterEqual(len(batches), 3)
        self.assertEqual([e for batch in batches for e in batch], entries)
        self.assertTrue(all(len(batch) <= 8 and len({e['tax'] for e in batch}) == 1 for batch in batches))
        with self.assertRaisesRegex(ValueError, '过长'):
            list(rule_compiler._review_batches([dict(entries[0], label='长'*30000)]))

    def test_correction_export_preserves_amounts_locally_only(self):
        self.assertTrue(hasattr(rule_compiler.ReviewNotes, 'correction'))
        for scope in ('仅当期', '长期建议'):
            text = rule_compiler.ReviewNotes.correction('2026Q1', BASE, Decimal('100.15'), '93.71',
                                                       '剔除单列税款\n复核凭证', scope)
            self.assertIn('93.71', text)
            self.assertIn('100.15', text)
            notes = self.notes(text)
            self.assertEqual(bool(notes.lines), scope == '长期建议')
            self.assertNotIn('93.71', str(notes.lines))
            self.assertNotIn('100.15', str(notes.lines))
        with self.assertRaises(ValueError):
            rule_compiler.ReviewNotes.correction('2026Q1', BASE, None, '100.555', '核实', '长期建议')

    def test_one_off_corrections_never_learned(self):
        notes = self.notes('[仅当期] stamp_goods_base 临时调整\n[长期建议] stamp_goods_base 复核合同')
        self.online(notes=notes, share_notes=True)
        self.assertNotIn('临时调整', self.payload)
        self.assertIn('复核合同', self.payload)

    def test_cli_offline_references(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            generate_mock_data(root)
            note = root / 'notes.txt'
            note.write_text('买卖合同计税依据需核实', encoding='utf-8')
            path = root / 'saved.json'
            args = ['cli.py', 'compile', '--offline', '--rules', str(path), '--notes', str(note),
                    '--ledgers', *(str(ledger_path(root, p)) for p in TRAINING_PERIODS),
                    '--returns', *(str(return_path(root, p)) for p in TRAINING_PERIODS)]
            with patch('sys.argv', args):
                self.assertEqual(cli.main(), 0)
            self.assertIn('D1-L1', path.read_text(encoding='utf-8'))
