"""Mixed loose and archived accounting, filing and note uploads."""
from io import BytesIO
import json
from pathlib import Path
import unittest
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook

from core import data_io as io
from core.schema import DRAFT_NOTICE


PERIOD = '2025Q1'
LEDGER = dict(zip(io.LEDGER_COLUMNS, (PERIOD, '6001', '主营业务收入', 0, 100)))
VAT = dict(zip(io.RETURN_COLUMNS, (PERIOD, '增值税', 'vat_due', '增值税应纳税额', 13)))
STAMP = dict(zip(io.RETURN_COLUMNS, (PERIOD, '印花税', 'stamp_goods_due', '买卖合同应纳印花税', '0.03')))
NOTE = ('意见.MD', '核对销售合同'.encode())


def rows(*records):
    return json.dumps(records, ensure_ascii=False).encode()


def archive(*files):
    out = BytesIO()
    with ZipFile(out, 'w', ZIP_DEFLATED) as z:
        for name, data in files:
            z.writestr(name, data)
    return out.getvalue()


def workbook(*sheets):
    book = Workbook()
    book.remove(book.active)
    for title, table in sheets:
        sheet = book.create_sheet(title)
        for row in table:
            sheet.append(row)
    out = BytesIO()
    book.save(out)
    return out.getvalue()


class MixedUploadTests(unittest.TestCase):
    def test_single_json_reports_use_content_even_with_misleading_names_or_extra_columns(self):
        for ledger in (LEDGER, LEDGER | {'税种': '增值税'}):
            data = rows(ledger)
            self.assertEqual(io.parse_mixed_uploads([('税表.JSON', data)]),
                             ([io.parse_ledger('账.json', data)], [], []))
        for filing in (VAT, VAT | {'科目名称': '主营业务收入'}):
            data = rows(filing)
            self.assertEqual(io.parse_mixed_uploads([('余额表.json', data)]),
                             ([], [io.parse_return('税.json', data)], []))

    def test_generator_mixed_zip_merge_and_sort_deduplicates_reports(self):
        later = LEDGER | {'期间': '2025Q2'}
        packet = archive(('财务/甲.json', rows(LEDGER)), ('税/乙.json', rows(VAT)), ('说明/反馈.Txt', b'note'))
        files = [('账.json', rows(later, LEDGER)), NOTE, ('1.ZIP', packet),
                 ('印花税.json', rows(STAMP)), ('副本.json', rows(VAT))]
        self.assertEqual(io.parse_mixed_uploads(iter(files)), (
            io.parse_ledgers('账.json', rows(LEDGER, later)), [io.parse_return('税.json', rows(VAT, STAMP))],
            [NOTE, ('1.ZIP/说明/反馈.Txt', b'note')]))

    def test_single_workbook_multiple_report_types_and_auxiliary_notice(self):
        book = workbook(('账表', [io.LEDGER_COLUMNS, list(LEDGER.values())]),
                        ('申报', [io.RETURN_COLUMNS, list(VAT.values())]))
        aux = ('附表.csv', '现金流量表\n项目,本期金额\n经营活动产生的现金流量,8000\n投资活动产生的现金流量,300\n'.encode())
        notices = []
        result = io.parse_mixed_uploads([aux, ('资料.xlsx', book)], notice=notices.append)
        self.assertEqual(result, ([io.parse_ledger('账.json', rows(LEDGER))], [io.parse_return('税.json', rows(VAT))], []))
        self.assertIn('附表.csv', notices[0])
        with self.assertRaisesRegex(ValueError, '辅助财务报表'):
            io.parse_mixed_uploads([aux])

    def test_pdf_archive_matches_legacy_classifier(self):
        base = Path(__file__).with_name('fixtures')
        packet = archive(('甲.pdf', (base / 'ledger_pdf/history.pdf').read_bytes()),
                         ('乙.pdf', (base / 'vat_input_pdf/history.pdf').read_bytes()))
        self.assertEqual(io.parse_mixed_uploads([('包.zip', packet)]), (*io.parse_history_bundle('包.zip', packet), []))

    def test_note_only_and_legacy_contract(self):
        self.assertEqual(io.parse_mixed_uploads([NOTE]), ([], [], [NOTE]))
        self.assertEqual(io.parse_mixed_uploads([('包.zip', archive(NOTE))]), ([], [], [('包.zip/意见.MD', NOTE[1])]))
        with self.assertRaisesRegex(ValueError, '格式不受支持'):
            io.parse_history_bundle('包.zip', archive(NOTE, ('账.json', rows(LEDGER)), ('税.json', rows(VAT))))
        with self.assertRaisesRegex(ValueError, '须同时包含'):
            io.parse_history_bundle('包.zip', archive(('税.json', rows(VAT))))

    def test_custom_extraction_is_opt_in_and_transactional(self):
        custom = [('old.tax.csv', b'old')]
        raw = ('one.TAX.CSV', b'raw')
        packet = ('包.zip', archive(('税/other.Tax.Csv', b'custom')))
        self.assertEqual(io.parse_mixed_uploads([raw, packet], custom=custom), ([], [], []))
        self.assertEqual(custom, [('old.tax.csv', b'old'), raw, ('包.zip/税/other.Tax.Csv', b'custom')])
        with self.assertRaises(ValueError):
            io.parse_mixed_uploads([raw])
        with self.assertRaises(ValueError):
            io.parse_mixed_uploads([raw, ('坏.json', b'{}')], custom=custom)
        self.assertEqual(len(custom), 3)

    def test_auto_export_custom_tax_from_exact_excel_and_csv_preserves_text(self):
        header = (*io.RETURN_COLUMNS, '纳税人识别号')
        taxpayer = '001234567890123'
        extra = (PERIOD, '房产税', '001', '房产,原值', '100.50', taxpayer)
        sheet = workbook(('税表', [header, [*VAT.values(), taxpayer], extra]))
        expected = (','.join(header) + '\r\n2025Q1,房产税,001,"房产,原值",100.50,001234567890123\r\n').encode()
        for item in [('汇总.xlsx', sheet), ('批次.zip', archive(('明细.csv', expected)))]:
            custom = []
            with self.subTest(name=item[0]):
                _, forms, _ = io.parse_mixed_uploads([item], custom=custom)
                self.assertEqual(len(forms), int(item[0].endswith('xlsx')))
                if forms:
                    self.assertEqual(forms[0].amounts, {'vat_due': 13})
                    self.assertEqual(forms[0].taxpayer, io.taxpayer_fingerprint(taxpayer))
                self.assertTrue(custom[0][0].endswith('.tax.csv'))
                self.assertEqual(custom[0][1], expected)
        wrong = rows(LEDGER | {'纳税人识别号': '91310000000000001A'})
        with self.assertRaisesRegex(ValueError, '纳税人识别号不一致'):
            io.parse_mixed_uploads([('明细.csv', expected), ('账.json', wrong)], custom=[])

    def test_custom_not_silently_lost_or_inferred_from_noncanonical_inputs(self):
        header = ','.join(io.RETURN_COLUMNS)
        other = '2025Q1,房产税,property_due,应交税款,20'
        data = (header + '\n2025Q1,增值税,vat_due,应纳税额,10\n' + other).encode()
        with self.assertRaises(ValueError):
            io.parse_mixed_uploads([('混合.csv', data)])
        custom = []
        _, forms, _ = io.parse_mixed_uploads([('混合.csv', data)], custom=custom)
        self.assertEqual(forms[0].amounts, {'vat_due': 10})
        self.assertEqual(custom[0][1].decode().splitlines(), [header, other])
        for text in (data.decode().replace('vat_due', 'vat_unknown'), data.decode().replace('申报金额', '本期金额'),
                     header + ',备注\n' + other + ',额外', header + '\n' + other + ',额外',
                     header + ',\n' + other, header + '\n' + other.rsplit(',', 1)[0],
                     header + '\n' + other.replace('property_due', 'vat_due'),
                     header + '\n2025Q1,增值税,vat_unrecognized,应纳税额,3'):
            with self.subTest(text=text), self.assertRaises(ValueError):
                io.parse_mixed_uploads([('误选.csv', text.encode())], custom=[])

    def test_conflicts_and_taxpayer_checked_across_types_and_periods(self):
        for record, changed, error in ((LEDGER, {'本期贷方发生额': 101}, '不一致'), (VAT, {'申报金额': 15}, '重复')):
            with self.subTest(error=error), self.assertRaisesRegex(ValueError, '副本.json.*' + error):
                io.parse_mixed_uploads([('原.json', rows(record)), ('包.zip', archive(('副本.json', rows(record | changed))))])
        with self.assertRaisesRegex(ValueError, '纳税人识别号不一致'):
            io.parse_mixed_uploads([('一.json', rows(LEDGER | {'纳税人识别号': '91310000000000001A'})),
                                    ('二.json', rows(VAT | {'期间': '2025Q2', '纳税人识别号': '91310000000000001B'}))])

    def test_invalid_filing_and_drafts_never_pass_as_filed(self):
        draft = workbook(('申报', [[DRAFT_NOTICE], io.RETURN_COLUMNS, list(VAT.values())]))
        for name, data in [('预填.xlsx', draft), ('草稿.json', b'{"period":"2025Q1","lines":[],"rule_digest":"x"}'),
                           ('非标.json', rows(VAT | {'栏位编码': 'unknown'})), ('不匹配.json', rows(VAT | {'税种': '印花税'})),
                           ('金额.json', rows(VAT | {'申报金额': 'NaN'})), ('两用.json', rows(VAT | LEDGER))]:
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, name):
                io.parse_mixed_uploads([('账.json', rows(LEDGER)), ('资料.zip', archive((name, data)))])

    def test_limits_across_archive_and_loose_uploads(self):
        for name in ('../note.md', '/note.md', 'C:/note.md', 'child.zip', 'bad.exe'):
            with self.subTest(name=name), self.assertRaises(ValueError):
                io.parse_mixed_uploads([('包.zip', archive((name, b'x')))])
        with patch.object(io, 'MAX_FILE_BYTES', 2), self.assertRaisesRegex(ValueError, '超过'):
            io.parse_mixed_uploads([NOTE])
        with patch.object(io, 'MAX_EXPANDED_BYTES', 500), self.assertRaisesRegex(ValueError, '总大小'):
            io.parse_mixed_uploads([('包.zip', archive(('a.txt', b'a' * 300))), ('b.txt', b'b' * 300)])
        with patch.object(io, 'MAX_ARCHIVE_ENTRIES', 1), self.assertRaisesRegex(ValueError, '条目'):
            io.parse_mixed_uploads([('包.zip', archive(NOTE, ('a.txt', b'a')))])
        book = workbook(('单', [io.LEDGER_COLUMNS, list(LEDGER.values())]))
        with ZipFile(BytesIO(book)) as z:
            size = sum(entry.file_size for entry in z.infolist())
        with patch.object(io, 'MAX_EXPANDED_BYTES', size + 1), self.assertRaisesRegex(ValueError, '工作簿解压后总大小'):
            io.parse_mixed_uploads([('1.xlsx', book), ('包.zip', archive(('2.xlsx', book)))])
