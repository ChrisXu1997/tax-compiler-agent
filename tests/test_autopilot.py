import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from core.autopilot import generate, save_feedback
from core.workspace import workspace_key
from mock_data_generator import TRAINING_PERIODS, HOLDOUT_PERIOD, generate_mock_data, ledger_path, return_path


def upload(path):
    return path.name, path.read_bytes()


class AutomaticTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        root = Path(directory.name)
        self.root, self.home = root, root / 'workspaces' / workspace_key('默认企业')
        generate_mock_data(root)
        self.history = [upload(path(root, period, '.json')) for period in TRAINING_PERIODS
                        for path in (ledger_path, return_path)]
        self.current = upload(ledger_path(root, HOLDOUT_PERIOD, '.json'))
        self.notes = ('习惯.md', 'vat_service_sales 服务等销售额需核对合同'.encode())

    def test_tryout_upload_has_no_holdout_tax_label(self):
        from io import BytesIO
        from zipfile import ZipFile
        from openpyxl import load_workbook
        from dev_console import _all_reports
        from mock_data_generator import automatic_example
        data = automatic_example()
        result = generate(self.home, [('example.zip', data)])
        self.assertEqual(result.counts, (5, 4, 1))
        self.assertEqual([item.draft.period for item in result.run.drafts], ['2026Q1'])
        with ZipFile(BytesIO(_all_reports(result))) as export:
            self.assertTrue(any(name.endswith('_draft.xlsx') for name in export.namelist()))
            review = export.read(next(name for name in export.namelist() if name.endswith('_review.md'))).decode()
            self.assertIn('差额 21,600.00 元', review)
            self.assertIn('差额 108.00 元', review)
            book = load_workbook(BytesIO(export.read('custom_2026Q1.xlsx')))
            self.assertEqual(book.active['E2'].value, 8585)
            self.assertEqual(book.worksheets[1].max_row, 5)
            self.assertIn('6602.04', book.active['G2'].value)

    def test_incremental_import_and_reopen(self):
        partial = generate(self.home, self.history[:4])
        self.assertFalse(partial.run.drafts)
        self.assertIn('4 期', str(partial.run.notices))
        trained = generate(self.home, self.history + [self.notes])
        self.assertFalse(trained.run.drafts)
        self.assertEqual(len(trained.rules[0].periods), 4)
        generated = generate(self.home, [self.current, self.notes])
        self.assertEqual([x.draft.period for x in generated.run.drafts], [HOLDOUT_PERIOD])
        self.assertEqual(generated.counts, (5, 4, 1))
        self.assertIn('D1-L1', str(generated.rules))
        reopened = generate(self.home)
        self.assertEqual(reopened.run, generated.run)
        self.assertEqual(reopened.counts, generated.counts)
        self.assertFalse(any(self.home.glob('*.xlsx')))

    def test_filed_period_moves_forward_without_learning_from_drafts(self):
        def redate(source, period):
            return source[0].replace('2025Q1', period), source[1].replace(b'2025Q1', period.encode())
        generate(self.home, self.history)
        waiting = generate(self.home, [redate(self.history[1], '2026Q1')])
        self.assertIn('2026Q1', str(waiting.run.notices))
        self.assertFalse(waiting.run.drafts)
        new = generate(self.home, [redate(self.history[0], '2026Q1'), redate(self.history[0], '2026Q2')])
        self.assertEqual(new.rules[0].periods[-1], '2026Q1')
        self.assertEqual([item.draft.period for item in new.run.drafts], ['2026Q2'])
        self.assertEqual(new.counts, (6, 5, 0))
        latest = generate(self.home, [redate(self.history[1], '2026Q2')])
        self.assertFalse(latest.run.drafts)
        self.assertEqual(latest.rules[0].periods[-1], '2026Q2')

    def test_mixed_enterprises_and_custom_incremental_export(self):
        from io import BytesIO
        from openpyxl import load_workbook
        from core.data_io import LEDGER_COLUMNS
        identity = '91310000ABCDEF1234'
        header = '期间,税种,栏位编码,栏位名称,申报金额,纳税人识别号\n'
        lines = [f'2025Q{i},附加测试,001,合同计税额,{100*i},{identity}\n' for i in range(1, 5)]
        def books(number):
            rows = [dict(zip(LEDGER_COLUMNS, [p, '6601', '合同费用', i * 100, 0]), 纳税人识别号=number)
                    for i, p in enumerate((*TRAINING_PERIODS, HOLDOUT_PERIOD), 1)]
            return '账表.json', json.dumps(rows).encode()
        generate(self.home, [('a.tax.csv', (header + lines[0]).encode())])
        with self.assertRaisesRegex(ValueError, '纳税人识别号'):
            generate(self.home, [books('91310000ABCDEF1235')])
        batch = [('new.tax.csv', (header + ''.join(lines)).encode()), books(identity)]
        generate(self.home, batch)
        result = generate(self.home)
        book = load_workbook(BytesIO(result.custom['custom_2026Q1.xlsx']))
        self.assertEqual(book.active['E2'].value, 500)
        self.assertEqual(book.active['C2'].value, '001')
        self.assertFalse(identity in (self.home / 'memory.json').read_text(encoding='utf-8'))
        self.assertEqual(result.custom.keys(), generate(self.home, batch).custom.keys())
        self.assertNotIn('缺少纳税人识别号', str(result.run.notices))

    def test_partial_tax_return_can_be_completed_without_changing_prior_amounts(self):
        name, data = self.history[1]
        rows = json.loads(data)
        partial = [(name, json.dumps(rows[:-1]).encode())]
        generate(self.home, partial + self.history[2:])
        ready = generate(self.home, [self.history[0], self.history[1], self.current])
        self.assertEqual(len(ready.run.drafts), 1)
        self.assertEqual(ready.counts, (5, 4, 0))

    def test_overlapping_flat_exports_in_one_batch_and_workpaper_rejection(self):
        from core.tax_executor import render_workpaper
        name, data = self.history[1]
        subset = ('印花税.json', json.dumps(json.loads(data)[:2]).encode())
        for pair in [[subset, (name, data)], [(name, data), subset]]:
            ready = generate(self.home, pair + [self.history[0], *self.history[2:], self.current])
            self.assertEqual(len(ready.run.drafts), 1)
        item = ready.run.drafts[0]
        system_text = render_workpaper(item.draft, item.rules).encode('utf-8-sig')
        with self.assertRaisesRegex(ValueError, '底稿'):
            generate(self.home, [('改名.txt', system_text)])
        self.assertEqual(generate(self.home).revision, ready.revision)

    def test_generated_markdown_is_not_an_accounting_instruction(self):
        from core.tax_executor import render_workpaper
        ready = generate(self.home, self.history + [self.current])
        item = ready.run.drafts[0]
        with self.assertRaisesRegex(ValueError, '底稿'):
            generate(self.home, [('notes.md', render_workpaper(item.draft, item.rules).encode())])
        self.assertEqual(generate(self.home).revision, ready.revision)

    def test_custom_cannot_impersonate_builtin_tax(self):
        for tax, key in [('增值税', '001'), ('别名', 'vat_due')]:
            data = f'期间,税种,栏位编码,栏位名称,申报金额\n2026Q1,{tax},{key},应纳额,2\n'
            with self.assertRaisesRegex(ValueError, '内置'):
                generate(self.home, [('foo.tax.csv', data.encode())])
        self.assertFalse((self.home / 'memory.json').exists())

    def test_conflict_rolls_back(self):
        generate(self.home, self.history + [self.current])
        old = (self.home / 'memory.json').read_bytes()
        name, data = self.history[1]
        rows = json.loads(data)
        rows[0]['申报金额'] = '81.15'
        with self.assertRaisesRegex(ValueError, '重复|冲突|不一致'):
            generate(self.home, [(name, json.dumps(rows).encode())])
        self.assertEqual((self.home / 'memory.json').read_bytes(), old)
        with self.assertRaises(ValueError):
            generate(self.home, [('bad.md', b'\x00')])
        self.assertEqual((self.home / 'memory.json').read_bytes(), old)

    def test_feedback_is_scoped_and_never_trains_on_draft(self):
        result = generate(self.home, self.history + [self.current])
        line = next(x for x in result.run.drafts[0].draft.lines if x.field == 'vat_service_sales')
        save_feedback(self.home, result.revision, HOLDOUT_PERIOD, line, '1', '本次退货', '仅当期')
        local = generate(self.home)
        self.assertNotIn('D1-L', str(local.rules))
        with self.assertRaisesRegex(ValueError, '更新'):
            save_feedback(self.home, result.revision, HOLDOUT_PERIOD, line, '1', '意见', '长期建议')
        save_feedback(self.home, local.revision, HOLDOUT_PERIOD, line, '1', '请核合同', '长期建议')
        updated = generate(self.home)
        self.assertIn('D1-L', str(updated.rules))
        self.assertEqual([x.amount for x in updated.run.drafts[0].draft.lines],
                         [x.amount for x in result.run.drafts[0].draft.lines])
        self.assertEqual(updated.counts[:2], (5, 4))

    @unittest.skipUnless(hasattr(AppTest, 'file_uploader'), '需要支持上传的 Streamlit')
    def test_dev_console_isolates_existing_company_and_mock_files(self):
        path = str(Path(__file__).resolve().parents[1] / 'dev_console.py')
        generate(self.home, [self.current, ('private.md', '仅供正式复核'.encode()), *self.history])
        before = (self.home / 'memory.json').read_bytes()
        dev = self.root / 'dev-workspaces'
        with patch('core.workspace.WORKSPACE_ROOT', self.home.parent), patch(
            'mock_data_generator.DEFAULT_MOCK_DIR', self.root / 'mock'
        ):
            app = AppTest.from_file(path, default_timeout=20).run()
            self.assertFalse(app.exception)
            self.assertFalse(any('仅供正式复核' in item.value for item in app.text))
            self.assertFalse(app.dataframe)
            app.file_uploader(key='auto_' + self.home.name).set_value([
                (name, data, 'application/octet-stream') for name, data in [self.current, *self.history]
            ]).run()
            self.assertFalse(app.exception)
            self.assertTrue((dev / self.home.name / 'memory.json').is_file())
            self.assertEqual((self.home / 'memory.json').read_bytes(), before)
            app.button[0].click().run()
            self.assertFalse(app.exception)
            self.assertTrue(ledger_path(dev / 'mock', HOLDOUT_PERIOD).is_file())
            self.assertFalse((self.root / 'mock').exists())

    @unittest.skipUnless(hasattr(AppTest, 'file_uploader'), '需要支持上传的 Streamlit')
    def test_ui_upload_and_reopen(self):
        path = str(Path(__file__).resolve().parents[1] / 'dev_console.py')
        with patch('core.workspace.WORKSPACE_ROOT', self.root / 'workspaces'):
            app = AppTest.from_file(path, default_timeout=20).run()
            key = 'auto_' + self.home.name
            app.file_uploader(key=key).set_value([(n, d, 'application/octet-stream')
                                                   for n, d in [self.current, self.notes, *self.history]]).run()
            for session in [app, AppTest.from_file(path, default_timeout=20).run()]:
                self.assertFalse(session.exception)
                self.assertTrue(any('2026Q1' in x.value for x in session.subheader))
                self.assertTrue(any('全部草稿' in x.label for x in session.get('download_button')))
            app.text_input[0].set_value('另一企业').run()
            self.assertFalse(app.dataframe)
