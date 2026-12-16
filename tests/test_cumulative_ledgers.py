from dataclasses import replace
from decimal import Decimal
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from core.cumulative_cache import load_cumulative, remember_cumulative
from core.cumulative_ledgers import prepare_cumulative_ledgers
from core.data_io import parse_ledger
from core.filing_workflow import compile_company_rules, execute_company
from core.schema import Account, Return, money
from core.workspace import dump_rulebook, parse_rulebook, workspace_key
from test_small_vat import workbook
from test_vat_carry import XLSX_MIME

ROOT = Path(__file__).resolve().parents[1]
REVENUE = "6001.01"
EXPENSE = "6602.09"
BASE, DUE = "stamp_goods_base", "stamp_goods_due"


def cumulative_upload(period, credit, expense):
    return f"{period}.xlsx", workbook("余额表", [
        ["期间", "科目编码", "科目名称", "本年累计借方发生额", "本年累计贷方发生额"],
        [period, REVENUE, "主营业务收入", 0, credit],
        [period, EXPENSE, "管理费用-其他", expense, 0],
    ]), XLSX_MIME


def return_upload(declaration):
    output = json.dumps([
        {"期间": declaration.period, "税种": "印花税", "栏位编码": field, "栏位名称": field, "申报金额": str(value)}
        for field, value in declaration.amounts.items()
    ], ensure_ascii=False).encode()
    return f"{declaration.period}.json", output, "application/json"


class CumulativeLedgerTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        running_sales = running_expenses = 0
        cls.uploads = []
        cls.returns = []
        for month, sales in enumerate((40000, 53000, 84000, 72000, 65000, 96000, 110000), start=1):
            period = f"2026M{month:02d}"
            base = Decimal(sales) * Decimal("0.8")
            due = money(base * Decimal("0.0003"))
            running_sales += sales
            running_expenses += due
            cls.uploads.append(cumulative_upload(period, running_sales, running_expenses))
            if 2 <= month <= 5:
                cls.returns.append(Return(period, {BASE: base, DUE: due}))
        cls.ledgers = [parse_ledger(name, data) for name, data, _ in cls.uploads]
        cls.rules = compile_company_rules(cls.ledgers[:5], cls.returns, offline=True)

    def test_trains_on_deltas_and_uses_training_snapshot_with_only_next_ledger(self):
        rules = parse_rulebook(dump_rulebook(self.rules).encode())
        self.assertEqual(list(rules[0].cumulative_ledger), ["2026M05"])
        item = execute_company([self.ledgers[5]], rules).drafts[0]
        self.assertEqual(item.draft.ledger_periods, ("2026M05", "2026M06"))
        amounts = {line.field: line.amount for line in item.draft.lines}
        self.assertEqual(amounts[BASE], 76800)
        self.assertEqual(amounts[DUE], Decimal("23.04"))
        self.assertEqual(amounts["stamp_booked"], Decimal("23.04"))
        run = execute_company([self.ledgers[6]], rules)
        self.assertFalse(run.drafts)
        self.assertTrue(any("需要上期累计余额表 2026M06" in notice for notice in run.notices))

    def test_year_reset_and_no_guessing_for_removed_or_renamed_accounts(self):
        previous, current = self.ledgers[4:6]
        for scenario, accounts in (
            ("removed", {REVENUE: current.accounts[REVENUE]}),
            ("renamed", current.accounts | {EXPENSE: replace(current.accounts[EXPENSE], name="管理费用-差旅")}),
        ):
            with self.subTest(scenario=scenario):
                prepared, pending = prepare_cumulative_ledgers(
                    [replace(current, accounts=accounts)], {previous.period: previous},
                )
                self.assertFalse(prepared)
                self.assertIn(EXPENSE, pending[current.period])
        january = replace(current, period="2027M01", accounts={REVENUE: Account(
            REVENUE, "主营业务收入", Decimal(0), Decimal(39000),
        )})
        prepared, pending = prepare_cumulative_ledgers([january], {previous.period: previous})
        self.assertFalse(pending)
        self.assertFalse(prepared[0].cumulative)
        self.assertEqual(prepared[0].revenue(), 39000)

    def test_training_snapshot_takes_precedence_over_old_cache(self):
        previous, current = self.ledgers[4:6]
        overwritten = replace(previous, accounts=previous.accounts | {
            REVENUE: replace(previous.accounts[REVENUE], credit=previous.accounts[REVENUE].credit + 10000),
        })
        draft = execute_company([current], self.rules, supporting_cumulative=(overwritten,)).drafts[0].draft
        self.assertEqual(draft.revenue, 96000)

    def test_new_period_movements_cannot_reuse_replaced_snapshot_for_subsequent_delta(self):
        june, july = self.ledgers[5:7]
        june_current, _ = prepare_cumulative_ledgers([june], {self.ledgers[4].period: self.ledgers[4]})
        corrected = replace(june_current[0], accounts=june_current[0].accounts | {
            REVENUE: replace(june_current[0].accounts[REVENUE], credit=Decimal("97000")),
        })
        with TemporaryDirectory() as directory:
            path = Path(directory) / "cumulative.json"
            remember_cumulative(path, [self.ledgers[4], june])
            before = path.read_bytes()
            run = execute_company([corrected, july], self.rules, supporting_cumulative=load_cumulative(path))
            self.assertEqual([item.draft.period for item in run.drafts], [june.period])
            self.assertTrue(any("2026M07 需要上期累计余额表 2026M06" in notice for notice in run.notices))
            self.assertEqual(path.read_bytes(), before)

            self.assertEqual([item.period for item in remember_cumulative(path, [corrected])], ["2026M05"])
            self.assertEqual([item.period for item in load_cumulative(path)], ["2026M05"])
            run = execute_company([july], self.rules, supporting_cumulative=load_cumulative(path))
            self.assertFalse(run.drafts)
            self.assertTrue(any("需要上期累计余额表 2026M06" in notice for notice in run.notices))

    def test_monthly_deltas_can_feed_quarterly_rule(self):
        ledgers, declarations = [], []
        for quarter, revenue in enumerate((51000, 80000, 60000, 91000), start=1):
            period = f"2025Q{quarter}"
            _, data, _ = cumulative_upload(period, revenue, Decimal(revenue) * Decimal("0.00024"))
            ledger = parse_ledger(f"{period}.xlsx", data)
            ledgers.append(replace(ledger, cumulative=False))
            base = Decimal(revenue) * Decimal("0.8")
            declarations.append(Return(period, {BASE: base, DUE: money(base * Decimal("0.0003"))}))
        rules = compile_company_rules(ledgers, declarations, offline=True)
        run = execute_company([self.ledgers[2]], rules, supporting_cumulative=tuple(self.ledgers[:2]))
        draft = run.drafts[0].draft
        self.assertEqual(draft.period, "2026Q1")
        self.assertEqual(draft.ledger_periods, ("2026M01", "2026M02", "2026M03"))
        self.assertEqual(next(line.amount for line in draft.lines if line.field == BASE), 141600)

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_reopens_workspace_and_accepts_one_current_file_per_month(self):
        with TemporaryDirectory() as destination, patch("core.workspace.WORKSPACE_ROOT", Path(destination) / "workspaces"):
            key = workspace_key("默认企业")
            app = AppTest.from_file(str(ROOT / "dev_console.py")).run()
            app.radio(key=f"mode_{key}").set_value("离线数学匹配")
            app.file_uploader(key=f"history_ledgers_{key}").set_value(self.uploads[:5])
            app.file_uploader(key=f"history_returns_{key}").set_value([return_upload(item) for item in self.returns])
            next(item for item in app.button if item.label == "编译企业专属税务规则").click().run()
            self.assertFalse(app.exception)
            self.assertTrue((Path(destination) / "dev-workspaces" / key / "rules.json").exists())

            for index, expected in ((5, Decimal("23.04")), (6, Decimal("26.40"))):
                fresh = AppTest.from_file(str(ROOT / "dev_console.py")).run()
                self.assertFalse(fresh.file_uploader(key=f"history_ledgers_{key}").value)
                fresh.file_uploader(key=f"current_ledger_{key}").set_value([self.uploads[index]]).run()
                self.assertFalse(fresh.exception)
                draft = fresh.session_state.draft.drafts[0].draft
                self.assertEqual(next(line.amount for line in draft.lines if line.field == DUE), expected)

    def test_command_line_reuses_cumulative_uploaded_in_previous_process(self):
        with TemporaryDirectory() as destination:
            root = Path(destination)
            (root / "rules.json").write_text(dump_rulebook(self.rules), encoding="utf-8")
            for index, expected in ((5, "23.04"), (6, "26.40")):
                name, data, _ = self.uploads[index]
                ledger = root / name
                ledger.write_bytes(data)
                process = subprocess.run(
                    [sys.executable, "-X", "utf8", "cli.py", "execute", "--ledger", ledger,
                     "--rules", root / "rules.json", "--cumulative-state", root / "cumulative.json",
                     "--output-dir", root], cwd=ROOT, encoding="utf-8", capture_output=True, timeout=30,
                )
                self.assertEqual(process.returncode, 0, process.stderr)
                draft = json.loads((root / f"{ledger.stem}_draft.json").read_text(encoding="utf-8"))
                self.assertEqual(next(line["amount"] for line in draft["lines"] if line["field"] == DUE), expected)
