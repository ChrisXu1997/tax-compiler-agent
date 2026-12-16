from dataclasses import replace
from decimal import Decimal
from io import BytesIO
import json
import unittest

from openpyxl import load_workbook

from core.draft_export import draft_xlsx
from core.filing_workflow import compile_company_rules, execute_company
from core.schema import MAX_RULE_ALTERNATIVES, STAMP_GOODS, STAMP_SOURCE, Account, Ledger, Return, money
from core.tax_executor import render_workpaper
from core.workspace import dump_rulebook, parse_rulebook

PRIMARY = "6001.01"
SECONDARY = "6001.02"
BASE, DUE = "stamp_goods_base", "stamp_goods_due"
PURCHASE = "1401.07"


def ledger(period: str, primary: Decimal, secondary: Decimal) -> Ledger:
    return Ledger(period, {
        PRIMARY: Account(PRIMARY, "主营业务收入-商品销售", Decimal(0), primary),
        SECONDARY: Account(SECONDARY, "主营业务收入-其他项目", Decimal(0), secondary),
    })


class RuleCandidateTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        ledgers, returns = [], []
        for index, amount in enumerate((40000, 63000, 55000, 92000), start=1):
            period = f"2025Q{index}"
            base = Decimal(amount)
            ledgers.append(ledger(period, base, base))
            returns.append(Return(period, {BASE: base, DUE: money(base * Decimal("0.0003"))}))
        cls.rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, returns, offline=True)).encode())

    def test_candidates_agree_then_diverge_without_a_new_account(self):
        rule = next(rule for rule in self.rules[0].rules if rule.field == BASE)
        self.assertGreater(rule.candidate_count, 1)
        self.assertTrue(rule.alternatives)
        consistent = ledger("2026Q1", Decimal(80000), Decimal("80000.02"))
        draft = execute_company([consistent], self.rules).drafts[0].draft
        self.assertEqual(next(line.amount for line in draft.lines if line.field == DUE), Decimal("24.00"))
        self.assertFalse(any(alert.code == "RULE_CANDIDATE_REVIEW" for alert in draft.alerts))

        differing = ledger("2026Q1", Decimal(80000), Decimal(120000))
        draft = execute_company([differing], self.rules).drafts[0].draft
        lines = {line.field: line for line in draft.lines}
        self.assertIsNone(lines[BASE].amount)
        self.assertIsNone(lines[DUE].amount)
        self.assertTrue({80000, 120000} <= {candidate.amount for candidate in lines[BASE].candidates})
        self.assertIn("RULE_CANDIDATE_REVIEW", {alert.code for alert in draft.alerts})
        self.assertNotIn("NEW_ACCOUNT", {alert.code for alert in draft.alerts})
        report = render_workpaper(draft, self.rules[0])
        self.assertIn("80,000.00 至 120,000.00", report)
        self.assertIn("候选复算", report)

    def test_missing_alternative_input_and_older_rulebook_require_review(self):
        current = ledger("2026Q1", Decimal(80000), Decimal(80000))
        incomplete = replace(current, accounts={PRIMARY: current.accounts[PRIMARY]})
        for options, account_book, message in (
            (self.rules, incomplete, "缺少本期输入"),
            (self._legacy_rules(), current, "请重新编译"),
        ):
            with self.subTest(message=message):
                draft = execute_company([account_book], options).drafts[0].draft
                affected = next(line for line in draft.lines if line.field == BASE)
                self.assertIsNone(affected.amount)
                self.assertIn(message, affected.status)
                if account_book is incomplete:
                    self.assertIn("6001.02 主营业务收入-其他项目", affected.status)

    def test_unknown_input_or_missing_backup_is_rejected_when_loading_rules(self):
        for invalid in ("a_6001_999_credit", None):
            with self.subTest(invalid=invalid):
                data = json.loads(dump_rulebook(self.rules))
                row = next(rule for rule in data["rules"] if rule["field"] == BASE)
                if invalid is None:
                    row["alternatives"].pop()
                else:
                    row["alternatives"][0] = invalid
                with self.assertRaisesRegex(ValueError, "备选公式|规则无效"):
                    parse_rulebook(json.dumps(data).encode())

    def test_outside_stored_candidate_limit_requires_review_even_when_retained_formulas_agree(self):
        def duplicated(period, amount):
            current = ledger(period, amount, amount)
            copies = {f"6001.{index:02}": Account(f"6001.{index:02}", "其他项目", Decimal(0), amount)
                      for index in range(3, 9)}
            return replace(current, accounts=current.accounts | copies)

        history = [duplicated(f"2025Q{quarter}", Decimal(41000 + quarter * 7500)) for quarter in range(1, 5)]
        returns = [Return(item.period, {BASE: item.accounts[PRIMARY].credit,
                                        DUE: item.accounts[PRIMARY].credit * Decimal("0.0003")})
                   for item in history]
        rules = compile_company_rules(history, returns, offline=True)
        rule = next(rule for rule in rules[0].rules if rule.field == BASE)
        self.assertGreater(rule.candidate_count, MAX_RULE_ALTERNATIVES + 1)
        self.assertEqual(len(rule.alternatives), MAX_RULE_ALTERNATIVES)
        draft = execute_company([duplicated("2026Q1", Decimal(80000))], rules).drafts[0].draft
        affected = next(line for line in draft.lines if line.field == BASE)
        self.assertEqual({item.amount for item in affected.candidates}, {80000})
        self.assertIsNone(affected.amount)
        self.assertIn("超过本地记录上限", affected.status)

    def test_flat_history_cannot_estimate_a_sales_allocation(self):
        revenue, base, due = map(Decimal, (100000, 80000, 24))
        history = [ledger(f"2025Q{quarter}", revenue, Decimal(0)) for quarter in range(1, 5)]
        returns = [Return(item.period, {BASE: base, DUE: due}) for item in history]
        ruleset, = compile_company_rules(history, returns, offline=True)
        self.assertTrue({BASE, DUE} <= set(ruleset.unresolved_fields))

    def test_rounded_stamp_history_does_not_shift_the_rate_on_new_business(self):
        books, returns = [], []
        for quarter, base in enumerate(map(Decimal, (38425, 72025, 29625, 47150)), 1):
            period = f"2025Q{quarter}"
            books.append(ledger(period, base, Decimal(0)))
            returns.append(Return(period, {BASE: base, DUE: money(base * STAMP_GOODS.rate)}))
        rules = compile_company_rules(books, returns, offline=True)
        due = next(rule for rule in rules[0].rules if rule.field == DUE)
        self.assertEqual(due.tax_rate, STAMP_GOODS.rate)
        current = ledger('2026Q1', Decimal(1000000), Decimal(0))
        draft = execute_company([current], rules).drafts[0].draft
        self.assertEqual(next(line.amount for line in draft.lines if line.field == DUE), Decimal('300.00'))

        # v1.0 could store an estimated slope even when each filing agrees with 0.03%.
        legacy = json.loads(dump_rulebook(rules))
        for rule in legacy['rules']:
            rule.pop('company_weights', None)
        old = next(r for r in legacy['rules'] if r['field'] == DUE)
        old.update(tax_rate='0.0003000600047965', formula='f_stamp_goods_base * 0.0003000600047965')
        restored, = parse_rulebook(json.dumps(legacy).encode())
        fixed = next(r for r in restored.rules if r.field == DUE)
        self.assertEqual(fixed.tax_rate, STAMP_GOODS.rate)
        self.assertIn('旧版', fixed.explanation)
        old['backtest'][0]['expected'] = '11.54'
        with self.assertRaises(ValueError):
            parse_rulebook(json.dumps(legacy).encode())

        # A one-cent discrepancy needs reconciliation, not a new fitted tax rate.
        filed = returns[0].amounts
        returns[0] = replace(returns[0], amounts=filed | {DUE: filed[DUE] + Decimal('0.01')})
        mismatched, = compile_company_rules(books, returns, offline=True)
        self.assertIn(DUE, mismatched.unresolved_fields)
        self.assertNotIn(BASE, mismatched.unresolved_fields)

    def test_purchase_contract_basis_is_added_to_learned_taxable_sales_share(self):
        history, returns = self._purchase_history()
        rules = parse_rulebook(dump_rulebook(compile_company_rules(history, returns, offline=True)).encode())
        primary = next(rule for rule in rules[0].rules if rule.field == BASE)
        self.assertEqual(primary.formula, "a_6001_01_credit * 0.8 + a_1401_07_debit")
        self.assertTrue(all(check.calculated == check.expected for check in primary.backtest))

        account = replace(history[0].accounts[PURCHASE], debit=Decimal(45000))
        current = ledger("2026Q1", Decimal(250000), Decimal(0))
        current = replace(current, accounts=current.accounts | {PURCHASE: account})
        draft = execute_company([current], rules).drafts[0].draft
        lines = {line.field: line for line in draft.lines}
        self.assertEqual((lines[BASE].amount, lines[DUE].amount), (245000, Decimal("73.50")))
        self.assertEqual({source.amount for source in lines[BASE].sources}, {250000, 45000})

        reversed_account = replace(account, credit=Decimal(1))
        for invalid, reason in ((current.accounts | {PURCHASE: reversed_account}, "反向发生额"),
                                ({code: item for code, item in current.accounts.items() if code != PURCHASE}, "缺少输入")):
            with self.subTest(reason=reason):
                invalid_draft = execute_company([replace(current, accounts=invalid)], rules).drafts[0].draft
                affected = {line.field: line for line in invalid_draft.lines}
                self.assertIsNone(affected[DUE].amount)
                self.assertIn(reason, affected[BASE].status)

    def test_purchase_mapping_requires_explicit_tax_basis_account_and_valid_direction(self):
        for name, credit in (("材料采购-库存商品", 0), ("材料采购-采购合同计税依据", 1)):
            with self.subTest(name=name, credit=credit):
                history, returns = self._purchase_history(name=name, credit=Decimal(credit))
                ruleset, = compile_company_rules(history, returns, offline=True)
                self.assertTrue({BASE, DUE} <= set(ruleset.unresolved_fields))

    def test_purchase_only_history_can_match_the_dedicated_account(self):
        history, returns = self._purchase_history(sales_share=Decimal(0))
        ruleset, = compile_company_rules(history, returns, offline=True)
        rule = next(rule for rule in ruleset.rules if rule.field == BASE)
        self.assertEqual(rule.formula, "a_1401_07_debit")

    def test_known_purchase_account_started_posting_after_training(self):
        historical, _ = self._purchase_history()
        historical = [replace(item, accounts=item.accounts | {PURCHASE: replace(item.accounts[PURCHASE], debit=Decimal(0))})
                      for item in historical]
        filed = []
        for item in historical:
            base = item.accounts[PRIMARY].credit * Decimal("0.8")
            filed.append(Return(item.period, {BASE: base, DUE: money(base * STAMP_GOODS.rate)},
                                frozenset({STAMP_SOURCE})))
        rules = compile_company_rules(historical, filed, offline=True)
        current = replace(historical[0], period="2026Q1")
        regular, = execute_company([current], rules).drafts
        with BytesIO(draft_xlsx(regular.draft, regular.rules.source_layouts)) as stream:
            workbook = load_workbook(stream, data_only=True)
            self.assertEqual(workbook["印花税税源填报对照"]["D2"].value, 80000)
            workbook.close()

        purchase = replace(current.accounts[PURCHASE], debit=Decimal(15000))
        current = replace(current, accounts=current.accounts | {PURCHASE: purchase})
        item, = execute_company([current], rules).drafts
        alerts = {alert.code for alert in item.draft.alerts}
        self.assertNotIn("NEW_ACCOUNT", alerts)
        self.assertIn("STAMP_PURCHASE_UNMAPPED", alerts)
        with BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)) as stream:
            workbook = load_workbook(stream, data_only=True)
            self.assertIsNone(workbook["印花税税源填报对照"]["D2"].value)
            workbook.close()

    @staticmethod
    def _purchase_history(name="材料采购-采购合同计税依据", credit=Decimal(0), sales_share=Decimal("0.8")):
        history, returns = [], []
        for index, (sales, purchases) in enumerate(((100000, 13000), (120000, 41000), (175000, 15000),
                                                     (160000, 99000)), start=1):
            period = f"2025Q{index}"
            current = ledger(period, Decimal(sales), Decimal(0))
            account = Account(PURCHASE, name, Decimal(purchases), credit)
            history.append(replace(current, accounts=current.accounts | {PURCHASE: account}))
            base = sales * sales_share + purchases
            returns.append(Return(period, {BASE: base, DUE: money(base * STAMP_GOODS.rate)}, frozenset({STAMP_SOURCE})))
        return history, returns

    def _legacy_rules(self):
        data = json.loads(dump_rulebook(self.rules))
        for rule in data["rules"]:
            rule.pop("alternatives")
        return parse_rulebook(json.dumps(data).encode())
