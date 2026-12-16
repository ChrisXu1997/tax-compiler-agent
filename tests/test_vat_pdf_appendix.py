from decimal import Decimal
from io import BytesIO
from pathlib import Path
import unittest

from openpyxl import load_workbook

from core.data_io import parse_ledger, parse_return
from core.draft_export import draft_xlsx
from core.filing_verify import compare_filed
from core.filing_workflow import compile_company_rules, execute_company
from core.schema import DRAFT_NOTICE, VAT_GENERAL_LEGACY, VAT_SALES_LEGACY, VAT_SMALL_UNIFIED
from core.workspace import dump_rulebook, parse_rulebook
from mock_data_generator import _quarter
from test_import_workflow import _native_ledger
from test_small_vat import tax_form
from test_unified_vat import ledger_bytes

FIXTURES = Path(__file__).with_name("fixtures") / "vat_appendix_pdf"


def _pdf(name):
    return parse_return(name, (FIXTURES / name).read_bytes())


class VATAppendixPDFTests(unittest.TestCase):
    def test_sales_appendix_supports_standalone_and_combined_legacy_returns(self):
        appendix = _pdf("appendix_only_2026M01.pdf")
        combined = _pdf("2026M01.pdf")
        self.assertEqual(appendix.source_layouts, {VAT_SALES_LEGACY})
        self.assertEqual(combined.source_layouts, {VAT_GENERAL_LEGACY, VAT_SALES_LEGACY})
        self.assertEqual(appendix.amounts["vat_goods_sales"], Decimal("828000.00"))
        self.assertEqual(combined.amounts["vat_goods_sales"], appendix.amounts["vat_goods_sales"])
        self.assertNotIn("vat_due", appendix.amounts)

    def test_rejects_duplicate_tables_conflicting_dates_and_failed_reconciliation(self):
        for filename, message in (
            ("duplicate_2026M01.pdf", "多份销售附表"),
            ("conflict_2026M01.pdf", "期间缺失或冲突"),
            ("inconsistent_2026M01.pdf", "销项税额与销售附表的合计不一致"),
        ):
            with self.subTest(filename=filename), self.assertRaisesRegex(ValueError, message):
                _pdf(filename)

    def test_legacy_pdf_plus_ledger_trains_and_populates_sales_lines_in_next_draft(self):
        balances = {}
        ledgers, returns = [], []
        for index in range(5):
            period = f"2026M{index + 1:02d}"
            source, _ = _quarter(index, period, balances)
            ledgers.append(parse_ledger(f"{period}.xlsx", _native_ledger(period, source)))
            if index < 4:
                returns.append(_pdf(f"{period}.pdf"))
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers[:-1], returns, offline=True)).encode())
        item = execute_company([ledgers[-1]], rules).drafts[0]
        comparison = compare_filed(item.draft, [_pdf("2026M05.pdf")])
        self.assertTrue(comparison.reconciled)
        self.assertEqual(comparison.counts, {"一致": 6})
        exported = draft_xlsx(item.draft, item.rules.source_layouts)
        book = load_workbook(BytesIO(exported), data_only=True)
        try:
            sheet = book["增值税销售附表填报对照"]
            self.assertEqual(sheet["D2"].value, 1252800)
            self.assertEqual(sheet["D4"].value, 313200)
            prefill = book["旧版增值税销售附表预填"]
            self.assertEqual(prefill["A1"].value, DRAFT_NOTICE)
            self.assertEqual(prefill["B3"].value, "2026-05-01 至 2026-05-31")
            self.assertEqual((prefill["K7"].value, prefill["L7"].value), ("9=1+3+5+7", "10=2+4+6+8"))
            entries = {(row[1], column): value for row in prefill.iter_rows(min_row=8, max_row=prefill.max_row - 1,
                                                                           values_only=True)
                       for column, value in enumerate(row[2:], start=1) if value is not None}
            self.assertEqual(entries, {("1", 9): 1252800, ("1", 10): 162864, ("5", 9): 313200, ("5", 10): 18792})
        finally:
            book.close()
        with self.assertRaisesRegex(ValueError, "申报草稿"):
            parse_return("销售附表2026M05.xlsx", exported)

    def test_unified_pdf_delivers_threshold_evidence_to_small_vat_rules(self):
        declared = _pdf("threshold_2027Q2.pdf")
        self.assertEqual(declared.source_layouts, {VAT_SMALL_UNIFIED})
        self.assertEqual(declared.amounts["vat_small_unified_threshold_sales"], 250000)
        periods = ("2026Q2", "2026Q3", "2026Q4")
        sales = (120000, 210000, 170000)
        returns = [tax_form(period, amount, mode="exempt") for period, amount in zip(periods, sales)]
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount))
                   for period, amount in zip((*periods, "2027Q2"), (*sales, 250000))]
        rules = compile_company_rules(ledgers, [*returns, declared], offline=True)
        self.assertEqual(rules[0].small_vat_mode, "exempt")
