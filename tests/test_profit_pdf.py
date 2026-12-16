from decimal import Decimal
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from core.data_io import parse_ledger, parse_ledgers, parse_return
from core.filing_verify import compare_filed
from core.schema import LEDGER_SOURCE, PROFIT_SOURCE
from core.workspace import workspace_key
from test_small_vat import tax_excel, tax_form
from test_vat_carry import XLSX_MIME

APP = Path(__file__).resolve().parents[1] / "dev_console.py"
FIXTURES = Path(__file__).with_name("fixtures") / "profit_pdf"
HISTORY = tuple(zip(("2026M01", "2026M02", "2026M03", "2026M04"), (400000, 450000, 550000, 620000)))


def _report(name):
    return parse_ledger(name, (FIXTURES / name).read_bytes())


class ProfitPDFTests(unittest.TestCase):
    def test_batch_uses_the_parent_company_profit_page_and_lists_the_consolidated_page(self):
        data = (FIXTURES / "mixed_profit_scope_2026M05.pdf").read_bytes()
        notices = []
        [entity] = parse_ledgers("财务报表.pdf", data, notice=notices.append)
        self.assertEqual((entity.period, entity.source_kind, entity.revenue()),
                         ("2026M05", PROFIT_SOURCE, Decimal(654321)))
        self.assertIn("第 1 页 · 合并利润表", notices[0])

    def test_distinguishes_explicit_period_amount_from_general_cumulative_amount(self):
        ordinary = _report("2026M05.pdf")
        small = _report("small_2026Q2.pdf")
        self.assertEqual((ordinary.period, ordinary.revenue()), ("2026M05", Decimal("2700000.00")))
        self.assertEqual((small.period, small.revenue()), ("2026Q2", Decimal("450000.00")))
        self.assertEqual(ordinary.source_kind, PROFIT_SOURCE)
        self.assertEqual(small.source_kind, PROFIT_SOURCE)
        self.assertTrue(ordinary.cumulative)
        self.assertFalse(small.cumulative)
        scaled = _report("wrong_unit.pdf")
        self.assertEqual((scaled.period, scaled.revenue()), ("2026M05", Decimal("1800000.00")))
        self.assertTrue(scaled.cumulative)

    def test_rejects_conflicting_period_multiple_forms_and_wrong_upload(self):
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledger("2026M06.pdf", (FIXTURES / "2026M05.pdf").read_bytes())
        with self.assertRaisesRegex(ValueError, "多份利润表"):
            _report("two_profits.pdf")
        with self.assertRaisesRegex(ValueError, "缺少文字层"):
            parse_ledger("扫描件.pdf", (FIXTURES.parent / "vat_pdf" / "no_text.pdf").read_bytes())
        with self.assertRaisesRegex(ValueError, "未识别到增值税主表或印花税申报资料"):
            parse_return("2026M05.pdf", (FIXTURES / "2026M05.pdf").read_bytes())
        with self.assertRaisesRegex(ValueError, "多份利润表"):
            parse_ledgers("历史利润表.pdf", (FIXTURES / "two_profits.pdf").read_bytes())

    def test_batched_financial_pdf_preserves_each_source_and_detects_invalid_pages(self):
        mixed = (FIXTURES / "mixed_financial_2027M05.pdf").read_bytes()
        notices = []
        ledgers = parse_ledgers("本期财务报表.pdf", mixed, separate_sources=True, notice=notices.append)
        self.assertEqual({item.source_kind: item.revenue() for item in ledgers},
                         {LEDGER_SOURCE: Decimal(198000), PROFIT_SOURCE: Decimal(654321)})
        self.assertEqual({item.period for item in ledgers}, {"2027M05"})
        self.assertEqual(len({item.taxpayer for item in ledgers}), 1)
        self.assertEqual(parse_ledgers("本期财务报表.pdf", mixed),
                         [item for item in ledgers if item.source_kind == LEDGER_SOURCE])
        for label in ("第 3 页", "第 4 页", "资产负债表", "现金流量表"):
            self.assertIn(label, notices[0])

        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            parse_ledgers("本期财务表.pdf", (FIXTURES / "mixed_taxpayer_2027M05.pdf").read_bytes())
        with self.assertRaisesRegex(ValueError, "第 4 页有未识别"):
            parse_ledgers("本期财务表.pdf", (FIXTURES / "mixed_unknown_2027M05.pdf").read_bytes())

        combined = parse_ledgers("历史利润表.pdf", (FIXTURES / "numbered_history_2026.pdf").read_bytes())
        self.assertEqual(combined, [_report(f"{period}.pdf") for period, _ in HISTORY])

    def test_cli_continues_with_one_pdf_per_month_and_read_only_verification(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            rules, state = root / "rules.json", root / "profit.json"
            history = []
            for period, month in HISTORY:
                path = root / f"{period}.xlsx"
                path.write_bytes(tax_excel(period, month))
                history.append(path)

            def cli(*args):
                result = subprocess.run(
                    [sys.executable, "-X", "utf8", "cli.py", *args, "--rules", rules],
                    cwd=APP.parent, capture_output=True, encoding="utf-8", timeout=30,
                )
                self.assertEqual(result.returncode, 0, result.stderr)
                return result.stdout

            cli("compile", "--offline", "--ledgers", FIXTURES / "numbered_history_2026.pdf",
                "--returns", *history)
            for period, due in (("2026M05", "6800.00"), ("2026M06", "5700.00")):
                cli("execute", "--ledger", FIXTURES / f"{period}.pdf", "--profit-state", state, "--output-dir", root)
                draft = json.loads((root / f"{period}_draft.json").read_text(encoding="utf-8"))
                self.assertEqual(next(line["amount"] for line in draft["lines"] if line["field"] == "vat_due"), due)
            before = state.read_bytes()
            independent = root / "2026M06.xlsx"
            independent.write_bytes(tax_excel("2026M06", 570000))
            summary = cli("verify", "--ledger", FIXTURES / "2026M06.pdf", "--filed-returns", independent,
                          "--profit-state", state, "--output-dir", root)
            self.assertIn("一致", summary)
            self.assertEqual(state.read_bytes(), before)

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_history_and_new_profit_pdfs_without_spreadsheet_conversion(self):
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"):
            key = workspace_key("默认企业")
            view = AppTest.from_file(str(APP)).run()
            view.radio(key=f"mode_{key}").set_value("离线数学匹配")
            view.file_uploader(key=f"history_ledgers_{key}").set_value([
                (f"{period}.pdf", (FIXTURES / f"{period}.pdf").read_bytes(), "application/pdf")
                for period, _ in HISTORY
            ])
            view.file_uploader(key=f"history_returns_{key}").set_value([
                (f"税表_{period}.xlsx", tax_excel(period, month), XLSX_MIME)
                for period, month in HISTORY
            ])
            next(item for item in view.button if item.label == "编译企业专属税务规则").click().run()
            self.assertFalse(view.exception)
            self.assertTrue((Path(directory) / "dev-workspaces" / key / "rules.json").exists())

            for period, previous, revenue, expected in (
                ("2026M05", "2026M04", 680000, 6800), ("2026M06", "2026M05", 570000, 5700),
            ):
                fresh = AppTest.from_file(str(APP)).run()
                self.assertFalse(fresh.file_uploader(key=f"history_ledgers_{key}").value)
                fresh.file_uploader(key=f"current_ledger_{key}").set_value([
                    (f"{period}.pdf", (FIXTURES / f"{period}.pdf").read_bytes(), "application/pdf"),
                ]).run()
                self.assertFalse(fresh.exception)
                draft = fresh.session_state.draft.drafts[0].draft
                self.assertEqual(draft.ledger_periods, (previous, period))
                self.assertEqual(draft.revenue, revenue)
                self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), expected)
                self.assertTrue(compare_filed(draft, [tax_form(period, revenue)]).reconciled)
