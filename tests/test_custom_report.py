"""End-to-end offline custom filing tests, including saved workbook cell types."""
import csv
from dataclasses import replace
from decimal import Decimal
from io import BytesIO, StringIO
import unittest

from openpyxl import load_workbook

from core.review_notes import ReviewNotes
from core.schema import Account, Ledger, money
from core.taxpayer import taxpayer_fingerprint


HEADER = ('期间', '税种', '栏位编码', '栏位名称', '申报金额')
ID = '91310000ABCDEF1234'
OTHER = '91310000ABCDEF1235'
PERIODS = ('2025Q1', '2025Q2', '2025Q3', '2025Q4')


def source(rows, header=HEADER, name='records.tax.csv'):
    stream = StringIO(newline='')
    writer = csv.writer(stream)
    writer.writerow(header)
    writer.writerows(rows)
    return name, stream.getvalue().encode('utf-8-sig')


def ledger(period, base):
    return Ledger(period, {'6601': Account('6601', '合同费用', Decimal(base), Decimal(0))})


def records(periods=PERIODS, tax='地方附加', key='001'):
    return [(period, tax, key, '合同计税额', 100 * i) for i, period in enumerate(periods, 1)]


def read(data):
    book = load_workbook(BytesIO(data), data_only=False)
    sheets = []
    for sheet in book:
        rows = iter(sheet.values)
        keys = next(rows)
        sheets.append([dict(zip(keys, row)) for row in rows])
    book.close()
    return sheets


class CustomReportTests(unittest.TestCase):
    def setUp(self):
        from core import custom_report
        self.api = custom_report
        self.history = [ledger(p, v) for p, *_, v in records()]
        self.current = ledger('2026Q1', '123.45')

    def build(self, rows, ledgers=None, notes=ReviewNotes()):
        return self.api.build_custom_reports([source(rows)], self.history + [self.current]
                                             if ledgers is None else ledgers, None, notes)

    def test_debit_credit_fixed_rate_and_evidence(self):
        amounts = ['113.35', '200.45', '323.57', '456.15', '999.95']
        books, rows = [], records()
        for p, base in zip((*PERIODS, '2026Q1'), amounts):
            value = Decimal(base)
            entry = ledger(p, (len(books) + 1) * 100)
            entry.accounts['6001'] = Account('6001', '许可收入', Decimal(0), value)
            books.append(entry)
            if p in PERIODS:
                rows.extend([(p, '地方附加', '002', '许可收入额', value),
                             (p, '地方附加', '003', '许可税额', money(value * Decimal('0.1')))])
        notes = ReviewNotes.parse([('notes.txt', '许可税额 请复核票据'.encode())])
        files, _ = self.build(rows, books[::-1], notes)
        self.assertEqual(list(files), ['custom_2026Q1.xlsx'])
        draft, history = read(files['custom_2026Q1.xlsx'])
        self.assertEqual([r['草稿金额'] for r in draft], [500, 999.95, 100])
        self.assertIn('6601', draft[0]['公式'])
        self.assertIn('借方', draft[0]['公式'])
        self.assertIn('贷方', draft[1]['公式'])
        self.assertIn('0.1', draft[2]['公式'])
        self.assertIn('D1-L1', draft[2]['复核笔记'])
        self.assertEqual(len(history), 12)
        self.assertTrue(all(r['回测金额'] == r['申报金额'] for r in history))
        self.assertEqual({r['历史期间'] for r in history}, set(PERIODS))

    def test_constant_low_variation_missing_field_and_penny_mismatch(self):
        rows = records()
        for i, p in enumerate(PERIODS):
            rows += [(p, '地方附加', 'A', '定额', 8), (p, '地方附加', 'B', '无变化', i % 2),
                     (p, '地方附加', 'C', '差一分', ('10', '20', '30.01', '40')[i]),
                     (p, '地方附加', 'D', '空金额', '' if i == 0 else (i + 1) * 100)]
            if i:
                rows.append((p, '地方附加', 'E', '新增栏位', (i + 1) * 100))
        files, _ = self.build(rows)
        draft, _ = read(next(iter(files.values())))
        self.assertEqual(len(draft), 6)
        self.assertEqual(draft[0]['草稿金额'], 123.45)
        for row in draft[1:]:
            self.assertIsNone(row['草稿金额'])
            self.assertTrue(row['人工复核原因'])

    def test_ambiguity_missing_and_renamed_accounts(self):
        competing = [ledger(p, v) for p, *_, v in records()]
        for book in competing:
            book.accounts['6602'] = Account('6602', '其他费用', Decimal(0), book.accounts['6601'].debit * 2)
        renamed = ledger('2026Q1', 10)
        renamed.accounts['6601'] = replace(renamed.accounts['6601'], name='其他费用')
        for books in (competing + [self.current], self.history + [renamed],
                      self.history + [Ledger('2026Q1', {})], self.history + [replace(
                          self.current, incomplete_accounts={'6601': ('2026M01',)})]):
            files, _ = self.build(records(), books)
            draft, _ = read(next(iter(files.values())))
            self.assertIsNone(draft[0]['草稿金额'])
            self.assertTrue(draft[0]['人工复核原因'])

    def test_quarter_aggregation_and_monthly_tax_grouping(self):
        months = [f'2025M{i:02d}' for i in range(1, 13)] + ['2026M01', '2026M02', '2026M03']
        books = [ledger(p, i * 100) for i, p in enumerate(months, 1)]
        rows = records(months[:12], '月税') + [(p, '季税', '001', '季金额', v)
                                              for p, v in zip(PERIODS, (600, 1500, 2400, 3300))]
        files, _ = self.build(rows, books)
        self.assertEqual(set(files), {f'custom_{p}.xlsx' for p in (*months[-3:], '2026Q1')})
        self.assertEqual(read(files['custom_2026Q1.xlsx'])[0][0]['草稿金额'], 4200)
        self.assertEqual(read(files['custom_2026M02.xlsx'])[0][0]['草稿金额'], 1400)
        files, _ = self.build(rows, books[:-1])
        self.assertNotIn('custom_2026Q1.xlsx', files)

    def test_groups_are_independent_and_empty_inputs_can_be_saved(self):
        rows = records() + records(PERIODS[:2], '尚未齐全')
        self.assertEqual(self.api.build_custom_reports([], [], None, ReviewNotes()), ({}, []))
        files, notices = self.build(rows, [])
        self.assertFalse(files)
        self.assertTrue(notices)
        files, notices = self.build(rows)
        self.assertEqual({r['税种'] for r in read(next(iter(files.values())))[0]}, {'地方附加'})
        self.assertTrue(any('尚未齐全' in n for n in notices))

    def test_one_outlier_cannot_determine_an_artificial_rate(self):
        # 0.100001 can be made to fit all four periods by rounding. Only one
        # period distinguishes that rate from 0.1, so it cannot be verified.
        books = [ledger(p, x) for p, x in zip(PERIODS, (1000, 2000, 3000, 100000))]
        rows = records()[:-1] + [(*records()[-1][:-1], '10000.10')]
        files, _ = self.build(rows, books + [self.current])
        draft, _ = read(next(iter(files.values())))
        self.assertIsNone(draft[0]['草稿金额'])
        self.assertTrue(draft[0]['人工复核原因'])

    def test_workbook_does_not_scan_existing_rows_for_each_append(self):
        from unittest.mock import patch
        from openpyxl.worksheet.worksheet import Worksheet
        calls = []
        getter = Worksheet.max_row.fget
        def count_scans(sheet):
            calls.append(sheet.title)
            return getter(sheet)
        rows = [row for i in range(30) for row in records(key=str(i))]
        with patch.object(Worksheet, 'max_row', property(count_scans)):
            files, _ = self.build(rows)
        self.assertLess(len(calls), 20)
        self.assertEqual(len(read(next(iter(files.values())))[1]), 120)

    def test_window_and_only_future_drafts(self):
        periods = ['2024M12'] + [f'2025M{i:02d}' for i in range(1, 13)]
        rows = records(periods)
        books = [ledger(p, v) for p, *_, v in rows[1:]]
        rows[0] = (*rows[0][:-1], 9999)
        files, _ = self.build(rows, books + [ledger('2024M03', 7), ledger('2026M01', 45)])
        self.assertEqual(list(files), ['custom_2026M01.xlsx'])
        draft, checks = read(next(iter(files.values())))
        self.assertEqual(len(checks), 12)
        self.assertEqual(draft[0]['草稿金额'], 45)

    def test_history_only_insufficient_and_wrong_source(self):
        for rows, books in ((records(), self.history), (records()[:3], self.history),
                            (records(), self.history[1:] + [self.current]),
                            (records(), self.history + [replace(self.current, cumulative=True)]),
                            (records(), self.history + [replace(self.current, source_kind='profit')])):
            files, notices = self.build(rows, books)
            self.assertFalse(files)
            self.assertTrue(notices)

    def test_taxpayer_cross_source_and_duplicate_conflicts(self):
        identified = source([(*r, ID) for r in records()], HEADER + ('纳税人识别号',))
        other = source([('2026Q1', '其他税', '01', '金额', 12, OTHER)], HEADER + ('纳税人识别号',))
        self.assertEqual(self.api.custom_taxpayer([identified]), taxpayer_fingerprint(ID))
        self.assertIsNone(self.api.custom_taxpayer([]))
        self.assertIsNone(self.api.custom_taxpayer([source(records())]))
        with self.assertRaisesRegex(ValueError, '纳税人'):
            self.api.custom_taxpayer([identified, other])
        with self.assertRaisesRegex(ValueError, '纳税人'):
            self.api.build_custom_reports([identified], [], taxpayer_fingerprint(OTHER), ReviewNotes())
        with self.assertRaisesRegex(ValueError, '纳税人'):
            self.api.build_custom_reports([identified], [replace(self.current, taxpayer=taxpayer_fingerprint(OTHER))],
                                          None, ReviewNotes())
        with self.assertRaisesRegex(ValueError, '重复|冲突'):
            self.build(records() + [(*records()[0][:-1], 555)])
        with self.assertRaisesRegex(ValueError, '重复|冲突'):
            self.build(records(), self.history + [ledger('2025Q1', 99)])

    def test_merge_normalizes_preserves_precision_and_is_idempotent(self):
        merge = self.api.merge_custom_history
        self.assertEqual(merge([], []), ([], None))
        raw = [('2025M01', '附加', '0009', '账款,净额', '999999999999.99', ID),
               ('2025M02', '附加', '0009', '账款,净额', '', ID)]
        rows = [('202501', *raw[0][1:-1]), ('2025M03', '附加', '0009', '账款,净额', '-0.10')]
        saved = [source(raw, HEADER + ('纳税人识别号',), 'private.tax.csv')]
        files, fingerprint = merge(saved, [source(rows), source(rows, name='extra.tax.csv')])
        self.assertEqual(fingerprint, taxpayer_fingerprint(ID))
        self.assertIsNone(self.api.custom_taxpayer(files))
        self.assertEqual(merge(files, files), (files, None))
        result = []
        for name, data in files:
            self.assertRegex(name, r'^[a-z0-9_]+\.tax\.csv$')
            self.assertNotIn(ID.encode(), data)
            reader = csv.reader(StringIO(data.decode('utf-8')))
            self.assertEqual(tuple(next(reader)), HEADER)
            result.extend(reader)
        self.assertEqual(result, [list(row[:-1]) for row in raw] + [list(rows[1])])

    def test_merge_rejects_internal_duplicates_and_cross_file_conflicts(self):
        merge = self.api.merge_custom_history
        row = records()[0]
        with self.assertRaisesRegex(ValueError, '重复|冲突'):
            merge([], [source([row, row])])
        blank = source([(*row[:-1], '')])
        complete = source([row])
        self.assertEqual(merge([blank], [complete]), merge([], [complete]))
        self.assertEqual(merge([complete], [blank]), merge([], [complete]))
        for conflict in [(*row[:-1], '100.01'), (*row[:-2], '名称不同', row[-1])]:
            with self.assertRaisesRegex(ValueError, '冲突'):
                merge([source([row])], [source([conflict])])
        def identified(number):
            return source([(*row, number)], HEADER + ('纳税人识别号',))
        with self.assertRaisesRegex(ValueError, '纳税人'):
            merge([identified(ID)], [identified(OTHER)])

    def test_merge_splits_on_row_boundaries_and_feeds_drafts(self):
        from unittest.mock import patch
        pieces = [source([row]) for row in records()]
        limit = max(len(data) for _, data in pieces) + 2
        with patch.object(self.api, 'MAX_FILE_BYTES', limit):
            files, fingerprint = self.api.merge_custom_history(pieces[:2], pieces[2:])
            self.assertGreater(len(files), 1)
            self.assertEqual(len({name for name, _ in files}), len(files))
            self.assertTrue(all(len(data) <= limit for _, data in files))
            drafts, _ = self.api.build_custom_reports(files, self.history + [self.current], fingerprint, ReviewNotes())
            self.assertEqual(read(next(iter(drafts.values())))[0][0]['草稿金额'], 123.45)

    def test_schema_and_invalid_csv(self):
        invalid = [source(records(), name='x.csv'), ('x.tax.csv', b'\xff'), source([]),
                   source(records(), HEADER[:-1] + ('栏位编码',)), source([records()[0][:-1]]),
                   source([('2025M13', '税', 'A', '金额', 1)]), source([(*records()[0][:-1], '1.234')]),
                   source([(*records()[0][:-1], 'NaN')]), source([(*records()[0], '123')], HEADER + ('纳税人识别号',))]
        for item in invalid:
            with self.subTest(name=item[0]), self.assertRaises(ValueError):
                self.api.custom_taxpayer([item])

    def test_text_and_filenames_never_turn_into_formulas_or_paths(self):
        rows = [(p, '=../../税', '=1+2', '=HYPERLINK("x")', v) for p, *_, v in records()]
        files, _ = self.build(rows + records())
        self.assertEqual(list(files), ['custom_2026Q1.xlsx'])
        book = load_workbook(BytesIO(next(iter(files.values()))), data_only=False)
        self.assertEqual(book.active.max_row, 3)
        for sheet in book:
            for row in sheet:
                self.assertFalse(any(cell.data_type == 'f' for cell in row))
        book.close()
