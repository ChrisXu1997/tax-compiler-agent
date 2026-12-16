"""Offline contract for nonstandard trial balance imports."""
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock

from openpyxl import Workbook

from core.data_io import parse_ledger
from core.excel_import import LEDGER_COLUMNS


HEADER = '账名,核算期,账号编码,贷发生,借发生,备注'
ROW = '测试科目,2025M03,0101,123.45,,机密备注'
SOURCE = (HEADER + '\n' + ROW).encode()
MAPPING = dict(zip(LEDGER_COLUMNS, (2, 3, 1, 5, 4)))


def fake_client(content):
    client = Mock()
    choice = Mock(finish_reason='stop')
    choice.message.refusal = None
    choice.message.content = content
    client.chat.completions.create.return_value.choices = [choice]
    return client


class HeaderMappingTest(unittest.TestCase):
    def setUp(self):
        from core import header_mapping
        self.hm = header_mapping

    def draft(self):
        draft = self.hm.suggest_mapping('private.csv', SOURCE)
        draft['mapping'] = MAPPING.copy()
        return draft

    def config(self):
        return self.hm.confirm_mapping('private.csv', SOURCE, self.draft(), approved=True)

    def test_schema_and_header_only(self):
        client = fake_client(json.dumps(MAPPING))
        draft = self.hm.suggest_mapping('private.csv', SOURCE, client=client, model='fake')
        args = client.chat.completions.create.call_args.kwargs
        schema = args['response_format']['json_schema']
        self.assertIs(schema['strict'], True)
        self.assertIs(schema['schema']['additionalProperties'], False)
        self.assertEqual(draft['mapping'], MAPPING)
        for text in ('private.csv', *ROW.split(',')):
            if text:
                self.assertNotIn(text, json.dumps([args, draft], ensure_ascii=False))
        self.assertIn('核算期', args['messages'][-1]['content'])
        with self.assertRaises(ValueError):
            self.hm.convert_ledger('input.csv', SOURCE, draft)

    def test_malformed_or_conflicting_model_answers(self):
        good = json.dumps(MAPPING, ensure_ascii=False)
        for bad in ('```' + good, good[:-1] + ',"期间":2}', '{}', '[]',
                    json.dumps(MAPPING | {'extra': 1}),
                    *(json.dumps(MAPPING | {'期间': x}) for x in (True, '2', 0, 7, 3))):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                self.hm.suggest_mapping('test.csv', SOURCE, client=fake_client(bad), model='fake')

    def test_reuse_across_periods_and_delimiters(self):
        config = self.config()
        data = SOURCE.decode().replace(',', '\t').replace('M03', 'M04').encode('utf-16')
        raw = self.hm.convert_ledger('new.tsv', data, config)
        self.assertEqual(raw, self.hm.convert_ledger('other.tsv', data, json.loads(json.dumps(config))))
        self.assertNotIn('机密备注', raw.decode())
        ledger = parse_ledger('standard.json', raw)
        self.assertEqual(ledger.period, '2025M04')
        self.assertEqual(ledger.accounts['0101'].credit, Decimal('123.45'))
        self.assertEqual(ledger.accounts['0101'].debit, 0)

    def test_requires_manual_confirmation_and_rejects_edits(self):
        for draft, approved in ((self.draft(), False), (self.hm.suggest_mapping('a.csv', SOURCE), True)):
            with self.assertRaises(ValueError):
                self.hm.confirm_mapping('a.csv', SOURCE, draft, approved=approved)
        config = self.config()
        config['mapping']['本期贷方发生额'] = 6
        with self.assertRaises(ValueError):
            self.hm.convert_ledger('test.csv', SOURCE, config)

    def test_wrong_table_and_sensitive_header_rejected_before_model(self):
        client = fake_client(json.dumps(MAPPING))
        for header in ('期间,税种,栏位编码,栏位名称,申报金额,备注', ROW.replace(',,', ',0,'),
                       HEADER.replace('备注', '账名'), HEADER.replace('备注', '测试有限公司')):
            with self.subTest(header=header), self.assertRaises(ValueError):
                self.hm.suggest_mapping('a.csv', header.encode(), client=client, model='fake')
        client.chat.completions.create.assert_not_called()

    def test_rejects_changed_header_bad_width_and_bad_amount(self):
        config = self.config()
        for text in (SOURCE.decode().replace('账名,核算期', '核算期,账名'), SOURCE.decode() + ',extra',
                     SOURCE.decode().replace('123.45', 'NaN'), SOURCE.decode() + '\n' + ROW):
            with self.assertRaises(ValueError) as caught:
                self.hm.convert_ledger('test.csv', text.encode(), config)
            self.assertNotIn('测试科目', str(caught.exception))

    def test_currency_and_wrong_basis_cannot_be_silently_dropped(self):
        for header, value in ((HEADER.replace('备注', '币别'), 'USD'),
                              (HEADER.replace('贷发生', '期末贷方余额'), '人民币')):
            source = (header + '\n' + ROW.replace('机密备注', value)).encode()
            with self.assertRaises(ValueError):
                draft = self.hm.suggest_mapping('a.csv', source)
                draft['mapping'] = MAPPING.copy()
                self.hm.confirm_mapping('a.csv', source, draft, approved=True)

    def test_comparative_amounts_rejected_in_suggestions_and_confirmation(self):
        for label in ('去年借方发生额', '去 年 同 期 借方', '前一月借方', '上个季度借方', '同期借方',
                      '历史借发生', 'Previous Debit', 'Last Year Debit', 'PY Debit', '借方同比'):
            data = SOURCE.decode().replace('借发生', label).encode()
            with self.subTest(label=label):
                draft = self.hm.suggest_mapping('a.csv', data)
                draft['mapping'] = MAPPING.copy()
                with self.assertRaisesRegex(ValueError, '期间口径'):
                    self.hm.confirm_mapping('a.csv', data, draft, approved=True)
                with self.assertRaisesRegex(ValueError, '期间口径'):
                    self.hm.suggest_mapping('a.csv', data, client=fake_client(json.dumps(MAPPING)), model='fake')

    def test_movement_cadence_and_currency_preserved(self):
        for label, replacement in [('贷发生', '本季贷方发生额'), ('贷发生', '贷发生(万元)'),
                                   ('备注', 'Currency'), ('备注', '单位')]:
            data = SOURCE.decode().replace(label, replacement).replace('机密备注', 'USD').encode()
            with self.subTest(replacement=replacement), self.assertRaises(ValueError):
                draft = self.hm.suggest_mapping('a.csv', data)
                draft['mapping'] = MAPPING.copy()
                self.hm.confirm_mapping('a.csv', data, draft, approved=True)

    def test_no_model_call_on_private_or_ambiguous_headers(self):
        client = fake_client(json.dumps(MAPPING))
        for extra in ['张三@example.org', 'Private Ltd', '纳税人识别号 9135', '纳税申报表', '账名']:
            with self.subTest(extra=extra), self.assertRaises(ValueError):
                data = HEADER.replace('备注', extra).encode()
                self.hm.suggest_mapping('test.csv', data, model='fake', client=client)
        client.chat.completions.create.assert_not_called()

    def test_xlsx_reuse_rejects_formula_and_multiple_sheets(self):
        book = Workbook()
        book.active.append(HEADER.split(','))
        book.active.append(ROW.split(','))
        def content():
            stream = BytesIO()
            book.save(stream)
            return stream.getvalue()
        cfg = self.config()
        self.assertEqual(self.hm.convert_ledger('b.xlsx', content(), cfg),
                         self.hm.convert_ledger('a.csv', SOURCE, cfg))
        book.active['D2'] = '=123.45'
        with self.assertRaises(ValueError):
            self.hm.convert_ledger('b.xlsx', content(), cfg)
        book.create_sheet()
        with self.assertRaises(ValueError):
            self.hm.suggest_mapping('b.xlsx', content())

    def test_cli_local_only(self):
        from map_ledger import main
        with TemporaryDirectory() as directory:
            src, draft, config, output = [str(Path(directory) / f) for f in
                                          ('input.csv', 'draft.json', 'config.json', 'out.json')]
            Path(src).write_bytes(SOURCE)
            main(['suggest', src, draft])
            proposal = json.loads(Path(draft).read_bytes())
            proposal['mapping'] = MAPPING.copy()
            Path(draft).write_text(json.dumps(proposal), encoding='utf8')
            main(['confirm', src, draft, config, '--yes'])
            main(['apply', src, config, output])
            self.assertEqual(parse_ledger('out.json', Path(output).read_bytes()).period, '2025M03')
            self.assertEqual(Path(src).read_bytes(), SOURCE)
