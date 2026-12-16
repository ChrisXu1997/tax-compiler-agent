from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from random import Random
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from core.excel_import import MAX_ROWS
from core.filing_workflow import compile_company_rules, execute_company
from core.math_matcher import find_candidates
from core.schema import Account, FORM_BY_KEY, MATCH_LIMIT_SUFFIX, STAMP, Ledger, Return, money
from core.workspace import save_workspace_rulebook, workspace_key

PERIODS = ("2025Q1", "2025Q2", "2025Q3", "2025Q4")
BASE_SPEC = FORM_BY_KEY["stamp_goods_base"]
SALES_CODE, CORRECTION_CODE = "6001.9997", "6001.9998"
EXPECTED_FORMULA = "(a_6001_9997_credit - a_6001_9998_debit) * 0.8"
ZERO = Decimal(0)


def chart_periods(noise_count: int, extra_periods: tuple[str, ...] = ()):
    random = Random(75012)
    ledgers, declarations = [], []
    sales = (120000, 160000, 235000, 260000, 350000)
    corrections = (1500, 24000, 42000, 9000, 10500)
    for period, credit, debit in zip((*PERIODS, *extra_periods), sales, corrections):
        rows = {
            f"6001.{index:04}": Account(f"6001.{index:04}", f"营业收入明细 {index}", ZERO,
                                        Decimal(random.randrange(20000, 145000)))
            for index in range(noise_count)
        }
        rows[SALES_CODE] = Account(SALES_CODE, "主营产品销售收入", ZERO, Decimal(credit))
        rows[CORRECTION_CODE] = Account(CORRECTION_CODE, "主营产品销售冲减", Decimal(debit), ZERO)
        base = (Decimal(credit) - Decimal(debit)) * Decimal("0.8")
        due = money(base * Decimal("0.0003"))
        rows["6602.09"] = Account("6602.09", "管理费用-其他", due, ZERO)
        ledgers.append(Ledger(period, rows))
        declarations.append(Return(period, {"stamp_goods_base": base, "stamp_goods_due": due}))
    return ledgers, declarations


class LargeChartTests(unittest.TestCase):
    def test_large_chart_finds_verified_pair_and_executes_with_current_ledger_only(self):
        ledgers, declarations = chart_periods(MAX_ROWS - 3, ("2026Q1",))
        rules = compile_company_rules(ledgers[:-1], declarations[:-1], offline=True)
        base = next(rule for rule in rules[0].rules if rule.field == BASE_SPEC.key)
        self.assertEqual(base.formula, EXPECTED_FORMULA)
        run = execute_company([ledgers[-1]], rules)
        actual = {line.field: line.amount for line in run.drafts[0].draft.lines if not line.audit}
        self.assertEqual(actual, declarations[-1].amounts)

    def test_batch_screen_produces_same_matches_as_exhaustive_scalar_search(self):
        ledgers, declarations = chart_periods(18)
        cases = [declarations, [
            Return(declaration.period, {BASE_SPEC.key: declaration.amounts[BASE_SPEC.key] + shift})
            for declaration, shift in zip(declarations, (Decimal("0.02"), Decimal("-0.01"), ZERO, Decimal("0.01")))
        ]]
        for index, rows in enumerate(cases):
            with self.subTest(index=index):
                history = list(zip(ledgers, rows))
                expected, _ = find_candidates(BASE_SPEC, history)
                with patch("core.math_matcher.PAIR_SCREEN_THRESHOLD", 0):
                    actual, _ = find_candidates(BASE_SPEC, history)
                self.assertTrue(actual)
                self.assertEqual(actual, expected)
                self.assertTrue(any(candidate.sources == ("a_6001_9997_credit", "a_6001_9998_debit")
                                    for candidate in actual))

    def test_search_limit_leaves_one_mapping_pending_and_preserves_independent_rule(self):
        ledgers, declarations = chart_periods(54, ("2026Q1",))
        with patch("core.math_matcher.MAX_SCREENED_PAIR_REPLAYS", 0):
            rules = compile_company_rules(ledgers[:-1], declarations[:-1], offline=True)
        ruleset = rules[0]
        self.assertIn(BASE_SPEC.key + MATCH_LIMIT_SUFFIX, ruleset.historical_unmapped_fields)
        self.assertIn(BASE_SPEC.key, ruleset.unresolved_fields)
        self.assertIn("stamp_booked", {rule.field for rule in ruleset.rules})
        draft = execute_company([ledgers[-1]], rules).drafts[0].draft
        self.assertIsNone(draft.tax_burden[STAMP])
        self.assertTrue(any(alert.code == "MATCH_SEARCH_LIMIT" and "买卖合同计税依据" in alert.message
                            for alert in draft.alerts))

    def test_search_limit_on_workpaper_field_still_saves_usable_tax_rules(self):
        ledgers, declarations = chart_periods(4, ("2026Q1",))
        expanded = []
        for ledger in ledgers:
            postings = ledger.accounts["6602.09"].debit
            copies = {f"6602.{index:03d}": Account(f"6602.{index:03d}", "其他费用", postings, ZERO)
                      for index in range(50)}
            expanded.append(replace(ledger, accounts=ledger.accounts | copies))

        with patch("core.math_matcher.MAX_SCREENED_PAIR_REPLAYS", 0):
            rules = compile_company_rules(expanded[:-1], declarations[:-1], offline=True)
        self.assertEqual(rules[0].unresolved_fields, ["stamp_booked"])
        with TemporaryDirectory() as directory:
            saved = save_workspace_rulebook(Path(directory), workspace_key("仿真企业"), rules)
        draft = execute_company([expanded[-1]], saved).drafts[0].draft
        self.assertEqual({line.field: line.amount for line in draft.lines if not line.audit},
                         declarations[-1].amounts)
