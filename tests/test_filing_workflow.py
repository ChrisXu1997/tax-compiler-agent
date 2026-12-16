from dataclasses import replace
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from core.cumulative_cache import load_cumulative, remember_cumulative
from core.data_io import parse_ledger, parse_return
from core.draft_export import draft_xlsx
from core.financial_cache import CacheTaxpayerMismatch
from core.filing_workflow import compile_company_rules, execute_company
from core.monthly_cache import RETAIN_RECENT_MONTHS, load_months, remember_months
from core.profit_cache import load_profit, remember_profit
from core.schema import (
    FORM_BY_KEY, PROFIT_REVENUE, PROFIT_REVENUE_LABEL, PROFIT_SOURCE, STAMP, VAT, Account, Ledger, Return,
)
from core.tax_executor import render_workpaper
from core.taxpayer import taxpayer_fingerprint
from core.workspace import (
    dump_rulebook, load_workspace_rulebook, parse_rulebook, save_workspace_rulebook, workspace_key,
)
from mock_data_generator import _quarter

APP = Path(__file__).resolve().parents[1] / "dev_console.py"


def _document(name: str, rows: list[dict]) -> tuple[str, bytes, str]:
    return name, json.dumps(rows, ensure_ascii=False, default=str).encode("utf-8"), "application/json"


def _fixture():
    ledger_files = []
    return_files = []
    quarter_totals = {}
    monthly_amounts = {}
    for year, month_count in ((2025, 12), (2026, 3)):
        for month in range(1, month_count + 1):
            period = f"{year}M{month:02}"
            index = (month - 1) % 4 if year == 2025 else month
            accounts, sheets = _quarter(index, period, {})
            ledger_files.append(_document(f"账表_{period}.json", accounts))
            stamp, vat = sheets.values()
            monthly_amounts[period] = {row["栏位编码"]: row["申报金额"] for row in vat}
            if year == 2025:
                return_files.append(_document(f"增值税_{period}.json", vat))
            quarter = f"{year}Q{(month - 1) // 3 + 1}"
            totals = quarter_totals.setdefault(quarter, {})
            for row in stamp:
                key = row["栏位编码"]
                existing = totals.setdefault(key, row | {"期间": quarter, "申报金额": Decimal(0)})
                existing["申报金额"] += row["申报金额"]
            if year == 2025 and month % 3 == 0:
                return_files.append(_document(f"印花税_{quarter}.json", list(totals.values())))
    return ledger_files[:12], return_files, ledger_files[12:], quarter_totals, monthly_amounts


class FilingWorkflowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.historic_files, cls.return_files, cls.current_files, cls.quarter_totals, cls.monthly_amounts = _fixture()
        cls.history = [parse_ledger(name, data) for name, data, _ in cls.historic_files]
        cls.returns = [parse_return(name, data) for name, data, _ in cls.return_files]
        cls.current = [parse_ledger(name, data) for name, data, _ in cls.current_files]
        cls.rules = compile_company_rules(cls.history, cls.returns, offline=True)

    def test_mixed_periods_have_independent_rules_and_exact_holdout_amounts(self):
        rules = parse_rulebook(dump_rulebook(self.rules).encode("utf-8"))
        self.assertEqual({tuple(rule.historical_tax_burden): len(rule.periods) for rule in rules},
                         {(STAMP,): 4, (VAT,): 12})
        result = execute_company(self.current, rules)
        self.assertFalse(result.notices)
        self.assertEqual(len(result.drafts), 4)
        for item in result.drafts:
            draft = item.draft
            amounts = {line.field: line.amount for line in draft.lines if not line.audit}
            if draft.period == "2026Q1":
                self.assertEqual(draft.ledger_periods, ("2026M01", "2026M02", "2026M03"))
                self.assertEqual(amounts["stamp_goods_due"],
                                 self.quarter_totals["2026Q1"]["stamp_goods_due"]["申报金额"])
                self.assertIn("2026M01、2026M02、2026M03", render_workpaper(draft, item.rules))
                workbook = load_workbook(BytesIO(draft_xlsx(draft)), data_only=True)
                self.assertEqual(workbook.sheetnames, ["复核状态", "印花税草稿"])
                workbook.close()
            else:
                self.assertEqual(list(draft.tax_burden), [VAT])
                self.assertEqual(amounts, self.monthly_amounts[draft.period])

    def test_missing_month_does_not_block_monthly_filing(self):
        run = execute_company([self.current[-1]], self.rules)
        self.assertEqual([item.draft.period for item in run.drafts], ["2026M03"])
        self.assertTrue(any("2026M01、2026M02" in notice for notice in run.notices))
        with self.assertRaisesRegex(ValueError, "2025M01"):
            compile_company_rules(self.history[1:], self.returns, offline=True)

    def _compile_through_february(self, january: Ledger, february: Ledger):
        declarations = []
        for month in (january, february):
            name, data, _ = _document(f"增值税_{month.period}.json", [
                {"期间": month.period, "税种": VAT, "栏位编码": field, "栏位名称": FORM_BY_KEY[field].label,
                 "申报金额": value}
                for field, value in self.monthly_amounts[month.period].items()
            ])
            declarations.append(parse_return(name, data))
        rules = compile_company_rules([*self.history, january, february],
                                      [*self.returns, *declarations], offline=True)
        return parse_rulebook(dump_rulebook(rules).encode("utf-8"))

    def test_quarter_end_reuses_months_already_imported_with_filed_history(self):
        january, february, march = self.current
        rules = self._compile_through_february(january, february)
        monthly = next(rule for rule in rules if VAT in rule.historical_tax_burden)
        quarterly = next(rule for rule in rules if STAMP in rule.historical_tax_burden)
        expected_months = [item.period for item in (*self.history[2:], january, february)]
        self.assertEqual(monthly.periods, expected_months)
        self.assertEqual(monthly.rules[0].backtest[0].period, expected_months[0])
        self.assertEqual(quarterly.periods, [f"2025Q{quarter}" for quarter in range(1, 5)])
        self.assertEqual(set(monthly.open_quarter), {january.period, february.period})
        run = execute_company([march], rules)
        self.assertFalse(run.notices)
        self.assertEqual({item.draft.period for item in run.drafts}, {march.period, "2026Q1"})
        stamp = next(item.draft for item in run.drafts if item.draft.period == "2026Q1")
        self.assertEqual(stamp.ledger_periods, (january.period, february.period, march.period))
        expected = self.quarter_totals["2026Q1"]["stamp_goods_due"]["申报金额"]
        self.assertEqual(next(line.amount for line in stamp.lines if line.field == "stamp_goods_due"), expected)

        invalid = monthly.model_copy(update={"open_quarter": {march.period: monthly.open_quarter[january.period]}})
        with self.assertRaisesRegex(ValueError, "季中月账快照期间无效"):
            invalid.validate_structure()

        # A correction in the local monthly cache overrides a historical snapshot.
        revenue = february.accounts["6001.01"]
        corrected = replace(february, accounts=february.accounts | {revenue.code: replace(
            revenue, credit=revenue.credit + Decimal("25000"),
        )})
        run = execute_company([march], rules, supporting_months=(corrected,))
        stamp = next(item.draft for item in run.drafts if item.draft.period == "2026Q1")
        self.assertEqual(next(line.amount for line in stamp.lines if line.field == "stamp_goods_due"),
                         expected + Decimal("6.00"))
        run = execute_company([replace(corrected, cumulative=True), march], rules)
        self.assertEqual([item.draft.period for item in run.drafts], [march.period])
        self.assertTrue(any("2026M02 需要上期累计余额表" in notice for notice in run.notices))

    def test_training_window_requires_all_selected_statements_and_tax_due_amounts(self):
        january = self.current[0]
        values = self.monthly_amounts[january.period]
        complete = Return(january.period, values)
        with self.assertRaisesRegex(ValueError, "缺少 2026M01 月度"):
            compile_company_rules(self.history, [*self.returns, complete], offline=True)
        missing_due = replace(complete, amounts={key: value for key, value in values.items() if key != "vat_due"})
        with self.assertRaisesRegex(ValueError, "缺少应纳税额栏位的期间：2026M01"):
            compile_company_rules([*self.history, january], [*self.returns, missing_due], offline=True)

    def test_training_reports_missing_periods_for_both_taxes_before_compiling(self):
        missing_periods = {"2025M01", "2025M03", "2025M07"}
        ledgers = [item for item in self.history if item.period not in missing_periods]
        forms = [replace(item, amounts={key: value for key, value in item.amounts.items() if key != "vat_due"})
                 if item.period == "2025M11" else item for item in self.returns]
        with patch("core.filing_workflow.compile_rules") as compiler:
            with self.assertRaises(ValueError) as rejected:
                compile_company_rules(ledgers, forms, offline=False)
            compiler.assert_not_called()
        report = str(rejected.exception)
        self.assertIn("印花税缺少同类历史财务资料", report)
        self.assertIn("2025Q1 缺少季度科目余额表，或补齐月度资料：2025M01、2025M03", report)
        self.assertIn("2025Q3 缺少季度科目余额表，或补齐月度资料：2025M07", report)
        self.assertIn("增值税缺少应纳税额栏位的期间：2025M11", report)
        for period in missing_periods:
            self.assertIn(f"缺少 {period} 月度科目余额表", report)

    def test_quarter_end_reuses_historic_cumulative_months_and_respects_corrections(self):
        january, february, march = self.current
        cumulative_january = replace(january, cumulative=True)
        cumulative_february = replace(february, cumulative=True, accounts={
            code: replace(account, debit=account.debit + january.accounts[code].debit,
                          credit=account.credit + january.accounts[code].credit)
            for code, account in february.accounts.items()
        })
        rules = self._compile_through_february(cumulative_january, cumulative_february)
        expected = self.quarter_totals["2026Q1"]["stamp_goods_due"]["申报金额"]
        revenue = cumulative_february.accounts["6001.01"]
        corrected = replace(cumulative_february, accounts=cumulative_february.accounts | {revenue.code: replace(
            revenue, credit=revenue.credit + Decimal("25000"),
        )})
        for cached, amount in (((), expected), ((corrected,), expected + Decimal("6.00"))):
            with self.subTest(corrected=bool(cached)):
                run = execute_company([march], rules, supporting_cumulative=cached)
                self.assertFalse(run.notices)
                stamp = next(item.draft for item in run.drafts if item.draft.period == "2026Q1")
                self.assertEqual(stamp.ledger_periods, (january.period, february.period, march.period))
                self.assertEqual(next(line.amount for line in stamp.lines if line.field == "stamp_goods_due"), amount)

    def test_missing_account_in_month_cannot_be_used_as_a_complete_quarter_amount(self):
        revenue_code = "6001.01"
        january, february, march = self.current
        incomplete = replace(january, accounts={code: account for code, account in january.accounts.items()
                                                  if code != revenue_code})
        run = execute_company([march], self.rules, supporting_months=(incomplete, february))
        drafts = {item.draft.period: item for item in run.drafts}
        monthly = drafts["2026M03"].draft
        self.assertEqual(next(line.amount for line in monthly.lines if line.field == "vat_due"),
                         self.monthly_amounts[march.period]["vat_due"])
        quarterly = drafts["2026Q1"]
        stamp_lines = {line.field: line for line in quarterly.draft.lines}
        self.assertIsNone(stamp_lines["stamp_goods_base"].amount)
        self.assertIsNone(stamp_lines["stamp_goods_due"].amount)
        self.assertIn("6001.01", stamp_lines["stamp_goods_base"].status)
        self.assertIn("缺 2026M01", stamp_lines["stamp_goods_base"].status)
        self.assertIsNone(quarterly.draft.tax_burden[STAMP])
        self.assertIn("缺 2026M01", render_workpaper(quarterly.draft, quarterly.rules))

        zero = replace(january.accounts[revenue_code], debit=Decimal(0), credit=Decimal(0))
        explicit_zero = replace(incomplete, accounts=incomplete.accounts | {revenue_code: zero})
        run = execute_company([march], self.rules, supporting_months=(explicit_zero, february))
        quarterly = next(item.draft for item in run.drafts if item.draft.period == "2026Q1")
        self.assertIsNotNone(next(line.amount for line in quarterly.lines if line.field == "stamp_goods_base"))

    def test_training_rejects_incomplete_quarter_revenue(self):
        first = self.history[0]
        incomplete = replace(first, accounts={code: account for code, account in first.accounts.items()
                                             if code != "6001.01"})
        with self.assertRaisesRegex(ValueError, "2025Q1.*无法建立税负基线.*6001.01.*2025M01"):
            compile_company_rules([incomplete, *self.history[1:]], self.returns, offline=True)

    def test_direct_quarter_export_takes_precedence(self):
        quarterly = replace(self.current[-1], period="2026Q1")
        run = execute_company([*self.current, quarterly], self.rules)
        stamp = next(item.draft for item in run.drafts if STAMP in item.draft.tax_burden)
        self.assertEqual(stamp.ledger_periods, ("2026Q1",))
        self.assertEqual(stamp.revenue, quarterly.revenue())

    def test_adding_missing_month_completes_quarter_from_cache(self):
        run = execute_company([self.current[1]], self.rules,
                              supporting_months=(self.current[0], self.current[2]))
        self.assertEqual({item.draft.period for item in run.drafts}, {"2026M02", "2026Q1"})
        self.assertFalse(run.notices)

    def test_failed_new_month_is_not_replaced_with_an_old_cached_copy(self):
        january, february, march = self.current
        corrected_february = replace(february, cumulative=True)
        run = execute_company([corrected_february, march], self.rules, supporting_months=(january, february))
        self.assertEqual([item.draft.period for item in run.drafts], [march.period])
        self.assertTrue(any("2026M02 需要上期累计余额表" in notice for notice in run.notices))
        self.assertTrue(any("2026Q1 缺少" in notice and "2026M02" in notice for notice in run.notices))

    def test_cumulative_replacement_stays_in_effect_after_reopening_workspace(self):
        january, february, march = self.current
        revenue_correction = Decimal("25000.00")
        cumulative_january = replace(january, cumulative=True)
        cumulative_february = replace(february, cumulative=True, accounts={
            code: replace(account, debit=account.debit + january.accounts[code].debit,
                          credit=account.credit + january.accounts[code].credit
                          + (revenue_correction if code == "6001.01" else Decimal(0)))
            for code, account in february.accounts.items()
        })
        with TemporaryDirectory() as directory:
            month_path = Path(directory) / "monthly.json"
            cumulative_path = Path(directory) / "cumulative.json"
            remember_months(month_path, [january, february], self.rules)
            old_copy = load_months(month_path, self.rules)
            remember_months(month_path, [cumulative_february], self.rules)
            remember_cumulative(cumulative_path, [cumulative_february])
            saved = load_months(month_path, self.rules)
            self.assertEqual(saved, (january,))

            for monthly in (saved, old_copy):
                with self.subTest(months_in_cache=len(monthly)):
                    run = execute_company([march], self.rules, supporting_months=monthly,
                                          supporting_cumulative=load_cumulative(cumulative_path))
                    self.assertEqual([item.draft.period for item in run.drafts], [march.period])
                    self.assertTrue(any("2026Q1 缺少" in notice and "2026M02" in notice for notice in run.notices))
                    self.assertTrue(any("2026M02 需要上期累计余额表 2026M01" in notice for notice in run.notices))

            remember_cumulative(cumulative_path, [cumulative_january])
            run = execute_company([march], self.rules, supporting_months=saved,
                                  supporting_cumulative=load_cumulative(cumulative_path))
            self.assertFalse(run.notices)
            stamp = next(item.draft for item in run.drafts if STAMP in item.draft.tax_burden)
            due = next(line.amount for line in stamp.lines if line.field == "stamp_goods_due")
            previous_due = self.quarter_totals["2026Q1"]["stamp_goods_due"]["申报金额"]
            self.assertEqual(due - previous_due, Decimal("6.00"))

    def test_direct_correction_replaces_cached_cumulative_month_for_later_quarter(self):
        january, february, march = self.current
        current = replace(february, accounts=february.accounts | {"6001.01": replace(
            february.accounts["6001.01"], credit=february.accounts["6001.01"].credit + Decimal("25000"),
        )})
        with TemporaryDirectory() as directory:
            month_path = Path(directory) / "monthly.json"
            cumulative_path = Path(directory) / "cumulative.json"
            previous = replace(february, cumulative=True)
            remember_cumulative(cumulative_path, [previous])
            remember_months(month_path, [january, current], self.rules)
            self.assertFalse(remember_cumulative(cumulative_path, [current]))
            self.assertFalse(load_cumulative(cumulative_path))

            result = execute_company([march], self.rules, supporting_months=load_months(month_path, self.rules),
                                     supporting_cumulative=load_cumulative(cumulative_path))
            self.assertFalse(result.notices)
            stamp = next(item.draft for item in result.drafts if STAMP in item.draft.tax_burden)
            due = next(line.amount for line in stamp.lines if line.field == "stamp_goods_due")
            original = self.quarter_totals["2026Q1"]["stamp_goods_due"]["申报金额"]
            self.assertEqual(due - original, Decimal("6.00"))

    def test_cache_retains_recent_months_and_uses_latest_version(self):
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / "months.json"
            latest = [replace(self.current[0], period=f"2026M{month:02}") for month in range(1, 9)]
            self.assertFalse(remember_months(path, latest, self.rules))
            updated = replace(latest[-1], accounts=dict(self.current[1].accounts))
            remember_months(path, [updated], self.rules)
            previous = remember_months(path, [replace(self.current[0], period="2026M09")], self.rules)
            self.assertEqual(len(previous), RETAIN_RECENT_MONTHS)
            self.assertEqual(next(ledger for ledger in previous if ledger.period == updated.period), updated)
            self.assertNotIn("2026M02", {ledger.period for ledger in previous})
            saved = path.read_bytes()
            self.assertIn(updated, remember_months(path, [replace(latest[-1], period="2026Q3")], self.rules))
            self.assertEqual(path.read_bytes(), saved)

    def test_financial_caches_cannot_be_read_or_overwritten_by_another_taxpayer(self):
        a = taxpayer_fingerprint("91310000000000001A")
        b = taxpayer_fingerprint("91310000000000001B")
        month = self.current[0]
        cumulative = replace(month, cumulative=True)
        profit = Ledger(month.period, {PROFIT_REVENUE: Account(
            PROFIT_REVENUE, PROFIT_REVENUE_LABEL, Decimal(0), Decimal(83300),
        )}, source_kind=PROFIT_SOURCE, cumulative=True)
        profit_rules = (self.rules[0].model_copy(update={"ledger_source": PROFIT_SOURCE}),)
        stores = (
            (lambda path, owner: remember_months(path, [month], self.rules, taxpayer=owner),
             lambda path, owner: load_months(path, self.rules, taxpayer=owner), month),
            (lambda path, owner: remember_cumulative(path, [cumulative], taxpayer=owner),
             lambda path, owner: load_cumulative(path, taxpayer=owner), cumulative),
            (lambda path, owner: remember_profit(path, [profit], profit_rules, taxpayer=owner),
             lambda path, owner: load_profit(path, taxpayer=owner), profit),
        )
        with TemporaryDirectory() as temporary:
            for index, (remember, load, expected) in enumerate(stores):
                with self.subTest(kind=expected.source_kind, index=index):
                    original = Path(temporary) / f"cache_{index}.json"
                    remember(original, None)
                    unbound = original.read_bytes()
                    self.assertEqual(load(original, None), (expected,))
                    with self.assertRaisesRegex(CacheTaxpayerMismatch, "缺少企业指纹"):
                        remember(original, a)
                    self.assertEqual(original.read_bytes(), unbound)

                    path = original.with_suffix(".bound.json")
                    remember(path, a)
                    bound = path.read_bytes()
                    self.assertEqual(load(path, a), (expected,))
                    for other in (b, None):
                        with self.assertRaisesRegex(CacheTaxpayerMismatch, "企业指纹不匹配"):
                            load(path, other)
                        with self.assertRaisesRegex(CacheTaxpayerMismatch, "企业指纹不匹配"):
                            remember(path, other)
                    self.assertEqual(path.read_bytes(), bound)

    def test_cli_quarter_end_uses_previous_months_and_verify_is_read_only(self):
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            rules = root / "rules.json"
            rules.write_text(dump_rulebook(self.rules), encoding="utf-8")
            months = root / "months.json"
            output = root / "drafts"

            def run(command, ledger, *options, expected=0):
                completed = subprocess.run(
                    [sys.executable, "-X", "utf8", "cli.py", command, "--ledger", ledger, "--rules", rules,
                     "--monthly-state", months, "--output-dir", output, *options],
                    cwd=APP.parent, capture_output=True, encoding="utf-8", timeout=40,
                )
                self.assertEqual(completed.returncode, expected, completed.stdout + completed.stderr)
                return completed.stdout

            for name, content, _ in self.current_files:
                ledger = root / name
                ledger.write_bytes(content)
                run("execute", ledger)
            quarterly = json.loads((output / f"2026Q1_{STAMP}_draft.json").read_text(encoding="utf-8"))
            self.assertEqual(quarterly["ledger_periods"], ["2026M01", "2026M02", "2026M03"])
            actual = self.quarter_totals["2026Q1"]
            due = next(line for line in quarterly["lines"] if line["field"] == "stamp_goods_due")
            self.assertEqual(Decimal(due["amount"]), actual["stamp_goods_due"]["申报金额"])
            declared = root / "已申报_2026Q1.json"
            declared.write_bytes(_document(declared.name, list(actual.values()))[1])
            saved = months.read_bytes()
            unrelated = root / "已申报_2026M02.json"
            unrelated.write_bytes(_document(unrelated.name, [{
                "期间": "2026M02", "税种": VAT, "栏位编码": "vat_due", "栏位名称": "增值税应纳税额",
                "申报金额": self.monthly_amounts["2026M02"]["vat_due"],
            }])[1])
            comparison = run("verify", ledger, "--filed-returns", declared, unrelated, "--check", expected=2)
            self.assertIn("一致 2 栏", comparison)
            self.assertIn(f"[UNVERIFIED_DRAFT] 2026M03 {VAT}", comparison)
            self.assertIn("[UNMATCHED_PERIOD] 2026M02", comparison)
            self.assertEqual(months.read_bytes(), saved)


    def test_same_tax_rejects_inconsistent_frequency_and_duplicated_upload(self):
        with self.assertRaisesRegex(ValueError, "账表|余额表重复"):
            execute_company([self.current[-1], self.current[-1]], self.rules)
        vat = next(item for item in self.returns if item.period == "2025M01")
        with self.assertRaisesRegex(ValueError, "增值税历史申报同时包含月度和季度"):
            compile_company_rules(self.history, [*self.returns, replace(vat, period="2025Q4")], offline=True)

    def test_single_tax_rule_update_preserves_other_tax_on_disk(self):
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            key = workspace_key("申报测试企业")
            save_workspace_rulebook(root, key, self.rules)
            self.assertEqual(load_workspace_rulebook(root, key), self.rules)
            vat = next(rule for rule in self.rules if VAT in rule.historical_tax_burden)
            updated = vat.model_copy(update={"compiler": "manual-verification"})
            save_workspace_rulebook(root, key, (updated,))
            reloaded = load_workspace_rulebook(root, key)
            self.assertIn(updated, reloaded)
            self.assertTrue(any(STAMP in rule.historical_tax_burden for rule in reloaded))
            with self.assertRaisesRegex(ValueError, "同一税种"):
                dump_rulebook((vat, updated))

    def test_cli_recompile_one_tax_preserves_other_tax_and_rejects_failed_update(self):
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            rules = root / "enterprise.lock"

            def write(files):
                for name, data, _ in files:
                    (root / name).write_bytes(data)
                return [root / name for name, _, _ in files]

            ledgers = write(self.historic_files)
            returns = write(self.return_files)
            stamp_files = [path for path in returns if path.name.startswith(STAMP)]

            def compile_history(declarations, expected=0):
                result = subprocess.run(
                    [sys.executable, "-X", "utf8", "cli.py", "compile", "--offline", "--ledgers", *ledgers,
                     "--returns", *declarations, "--rules", rules],
                    cwd=APP.parent, capture_output=True, encoding="utf-8", timeout=40,
                )
                self.assertEqual(result.returncode, expected, result.stdout + result.stderr)
                return result

            compile_history(returns)
            before = parse_rulebook(rules.read_bytes())
            compile_history(stamp_files)
            self.assertEqual(set(tax for item in parse_rulebook(rules.read_bytes())
                                 for tax in item.historical_tax_burden), {STAMP, VAT})
            self.assertIn(next(item for item in before if VAT in item.historical_tax_burden),
                          parse_rulebook(rules.read_bytes()))

            mismatches = []
            for index, path in enumerate(stamp_files, start=1):
                records = json.loads(path.read_bytes())
                for row in records:
                    row["申报金额"] = str(120 + index ** 3)
                mismatches.append(_document(f"bad_{path.name}", records))
            original = rules.read_bytes()
            failed = compile_history(write(mismatches), expected=1)
            self.assertIn("未获得可用申报规则", failed.stderr)
            self.assertEqual(original, rules.read_bytes())

            current = write(self.current_files)
            result = subprocess.run(
                [sys.executable, "-X", "utf8", "cli.py", "execute", "--ledger", *current,
                 "--rules", rules, "--output-dir", root],
                cwd=APP.parent, capture_output=True, encoding="utf-8", timeout=40,
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertTrue((root / f"2026M03_{VAT}_draft.xlsx").exists())
            self.assertTrue((root / f"2026Q1_{STAMP}_draft.xlsx").exists())

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_only_new_month_upload_across_sessions(self):
        with TemporaryDirectory() as temporary, patch("core.workspace.WORKSPACE_ROOT", Path(temporary) / "workspaces"), patch(
            "core.rule_compiler.model_configured", return_value=False
        ):
            key = workspace_key("默认企业")
            app = AppTest.from_file(str(APP)).run()
            app.file_uploader(key=f"history_ledgers_{key}").set_value(self.historic_files)
            app.file_uploader(key=f"history_returns_{key}").set_value(self.return_files)
            app.button[1].click().run()
            self.assertFalse(app.error)
            for index, file in enumerate(self.current_files):
                fresh = AppTest.from_file(str(APP)).run()
                self.assertFalse(fresh.file_uploader(key=f"history_ledgers_{key}").value)
                fresh.file_uploader(key=f"current_ledger_{key}").set_value([file]).run()
                self.assertFalse(fresh.exception)
                self.assertFalse(fresh.error)
                self.assertIn(f"2026M0{index + 1} · 增值税", [item.value for item in fresh.subheader])
            self.assertIn("2026Q1 · 印花税", [item.value for item in fresh.subheader])
            self.assertEqual(len([item for item in fresh.get("download_button") if item.label == "下载 Excel 申报草稿"]), 2)
