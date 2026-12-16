"""Exercise the filed-tax PDF importer with digital, synthetic test forms."""

from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from core.data_io import parse_ledger, parse_ledgers, parse_return, parse_returns
from core.draft_export import OFFICIAL_VAT_INPUTS, draft_xlsx
from core.filing_verify import compare_filed
from core.schema import VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED, VAT_PAYABLE, VAT_SMALL_UNIFIED, VAT_SPECIAL_INVOICE_INPUT
from core.workspace import workspace_key

PROJECT = Path(__file__).resolve().parents[1]
FIXTURES = Path(__file__).with_name("fixtures") / "vat_pdf"
INPUT_FIXTURES = FIXTURES.parent / "vat_input_pdf"
LEDGER_FIXTURES = FIXTURES.parent / "ledger_pdf"
HISTORY = (
    ("2027M01", 110000, 10000, 2600, 210),
    ("2027M02", 180000, 9000, 7400, 980),
    ("2027M03", 130000, 13500, 4350, 630),
    ("2027M04", 145000, 8500, 5200, 140),
)
CURRENT = ("2027M05", 198000, 10000, 2800, 320)


def _pdf(name):
    return parse_return(name, (FIXTURES / name).read_bytes())


class PDFReturnTests(unittest.TestCase):
    def test_reads_current_amounts_and_taxpayer_kind_from_native_pdf(self):
        prior = _pdf("legacy_2026M12.pdf")
        self.assertEqual(prior.source_layouts, {VAT_GENERAL_LEGACY})
        self.assertEqual(prior.period, "2026M12")
        self.assertEqual(prior.amounts["vat_due"], 3300)
        unified = _pdf("2027M05.pdf")
        self.assertEqual(unified.source_layouts, {VAT_GENERAL_UNIFIED})
        self.assertEqual(unified.amounts[VAT_PAYABLE], 6880)
        small = _pdf("small_2027Q2.pdf")
        self.assertEqual(small.source_layouts, {VAT_SMALL_UNIFIED})
        self.assertEqual(small.amounts["vat_due"], 4500)

    def test_rejects_conflicting_periods_missing_text_and_malformed_pdf(self):
        data = (FIXTURES / "2027M05.pdf").read_bytes()
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_return("2027M06.pdf", data)
        with self.assertRaisesRegex(ValueError, "缺少文字层"):
            _pdf("no_text.pdf")
        with self.assertRaisesRegex(ValueError, "已加密"):
            _pdf("encrypted.pdf")
        with self.assertRaisesRegex(ValueError, "多份增值税主表"):
            _pdf("multiple.pdf")
        with self.assertRaisesRegex(ValueError, "PDF 结构无法解析"):
            parse_return("bad.pdf", b"%PDF-1.4\n%%EOF")

    def test_batch_pdf_groups_by_period_and_requires_unambiguous_pages(self):
        history = (FIXTURES / "history_2027.pdf").read_bytes()
        forms = parse_returns("历史增值税.pdf", history)
        self.assertEqual(forms, [_pdf(f"{period}.pdf") for period, *_ in HISTORY])
        with self.assertRaisesRegex(ValueError, "多份增值税主表"):
            parse_return("历史增值税.pdf", history)
        with self.assertRaisesRegex(ValueError, "多份增值税主表"):
            parse_returns("重复主表.pdf", (FIXTURES / "multiple.pdf").read_bytes())
        with self.assertRaisesRegex(ValueError, "多期 PDF 的文件名与页内申报所属期冲突"):
            parse_returns("2027M06.pdf", history)
        with self.assertRaisesRegex(ValueError, "多期 PDF 第 2 页须标有唯一申报所属期"):
            parse_returns("缺少所属期.pdf", (FIXTURES / "undated_appendix_batch.pdf").read_bytes())

    def test_rejects_duplicate_incomplete_and_inconsistent_input_appendix(self):
        for name, message in (("duplicate.pdf", "多份进项附表"), ("mismatch.pdf", "0B02 与进项附表 2A00"),
                              ("truncated.pdf", "进项附表栏次不完整"), ("standalone.pdf", "同一期新版增值税主表")):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, message):
                parse_return(name, (INPUT_FIXTURES / name).read_bytes())

    def test_ledger_pdf_batches_periods_and_scales_multi_page_amounts(self):
        historic = parse_ledgers("历史余额表.pdf", (LEDGER_FIXTURES / "history.pdf").read_bytes())
        self.assertEqual([(ledger.period, ledger.revenue()) for ledger in historic],
                         [(row[0], Decimal(row[1])) for row in HISTORY])
        current = parse_ledger("本期余额表.pdf", (LEDGER_FIXTURES / "holdout.pdf").read_bytes())
        self.assertEqual((current.period, current.revenue()), ("2027M05", Decimal(198000)))
        self.assertEqual(current.accounts["2221.01.08"].debit, Decimal(1750))
        self.assertEqual(current.taxpayer, historic[0].taxpayer)
        self.assertIsNotNone(current.taxpayer)
        for name, message in (("duplicate.pdf", "科目编码 .* 重复"), ("mixed_basis.pdf", "同时包含本期和累计"),
                              ("unknown_page.pdf", "未识别的科目余额表续页")):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, message):
                parse_ledger(name, (LEDGER_FIXTURES / name).read_bytes())
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledger("2027M06.pdf", (LEDGER_FIXTURES / "holdout.pdf").read_bytes())

    def test_ledger_pdf_accepts_only_complete_and_unambiguous_numbered_continuations(self):
        full = parse_ledger("本期余额表.pdf", (LEDGER_FIXTURES / "holdout.pdf").read_bytes())
        continued = (LEDGER_FIXTURES / "numbered_continuation.pdf").read_bytes()
        self.assertEqual(parse_ledger("账表.pdf", continued), full)
        self.assertEqual(parse_ledgers("账表.pdf", continued), [full])
        self.assertEqual(parse_ledgers("历史账表.pdf", (LEDGER_FIXTURES / "numbered_history.pdf").read_bytes()),
                         parse_ledgers("历史账表.pdf", (LEDGER_FIXTURES / "history.pdf").read_bytes()))
        for filename, message in (
            ("numbered_missing_page.pdf", "缺少第 2 页及后续内容"),
            ("numbered_wrong_sequence.pdf", "缺少连续的第 2 页"),
            ("numbered_conflicting_period.pdf", "期间缺失或冲突"),
        ):
            with self.subTest(filename=filename), self.assertRaisesRegex(ValueError, message):
                parse_ledgers("账表.pdf", (LEDGER_FIXTURES / filename).read_bytes())

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_trains_with_pdf_and_reuses_rules_with_current_ledger_only(self):
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"):
            key = workspace_key("默认企业")
            app = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            app.radio(key=f"mode_{key}").set_value("离线数学匹配")
            app.file_uploader(key=f"history_ledgers_{key}").set_value([
                ("历史余额表.pdf", (LEDGER_FIXTURES / "numbered_history.pdf").read_bytes(), "application/pdf")
            ])
            app.file_uploader(key=f"history_returns_{key}").set_value([
                ("历史增值税.pdf", (INPUT_FIXTURES / "history.pdf").read_bytes(), "application/pdf")
            ])
            next(item for item in app.button if item.label == "编译企业专属税务规则").click().run()
            self.assertFalse(app.exception)
            self.assertTrue((Path(directory) / "dev-workspaces" / key / "rules.json").exists())

            fresh = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            self.assertFalse(fresh.file_uploader(key=f"history_returns_{key}").value)
            fresh.file_uploader(key=f"current_ledger_{key}").set_value([
                ("本期财务报表.pdf", (LEDGER_FIXTURES.parent / "profit_pdf" / "mixed_financial_2027M05.pdf").read_bytes(),
                 "application/pdf")
            ]).run()
            self.assertFalse(fresh.exception)
            self.assertTrue(any("第 3 页" in entry.value and "现金流量表" in entry.value for entry in fresh.text))
            item = fresh.session_state.draft.drafts[0]
            amounts = {line.field: line.amount for line in item.draft.lines}
            self.assertEqual(amounts[VAT_PAYABLE], Decimal(6880))
            self.assertEqual(amounts[VAT_SPECIAL_INVOICE_INPUT.key], Decimal(1750))
            actual = parse_return("已申报主附表.pdf", (INPUT_FIXTURES / "holdout.pdf").read_bytes())
            self.assertTrue(compare_filed(item.draft, [actual]).passed)
            output = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
            try:
                self.assertEqual(output[OFFICIAL_VAT_INPUTS]["D8"].value, 1750)
            finally:
                output.close()
