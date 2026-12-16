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
from zipfile import ZipFile

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from cli import write_draft
from core.cumulative_cache import load_cumulative, remember_cumulative
from core.cumulative_ledgers import prepare_cumulative_ledgers
from core.data_io import parse_ledger, parse_return
from core.draft_export import OFFICIAL_VAT_INPUTS, OFFICIAL_VAT_MAIN, OFFICIAL_VAT_SALES, OFFICIAL_VAT_TEMPLATE, draft_xlsx
from core.filed_carry_store import MAX_SAVED_PERIODS, load_filed_carry, save_filed_carry
from core.filing_verify import compare_filed
from core.filing_workflow import compile_company_rules, execute_company
from core.monthly_cache import load_months, remember_months
from core.official_forms import VAT_MAIN_ROWS, VAT_MAIN_TITLE
from core.schema import (Account, Return, VAT_GENERAL_LEGACY, VAT_GENERAL_UNIFIED, VAT_LEGACY_SALES_FORM,
                         VAT_INPUT_TRANSFER, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SALES_LEGACY, VAT_SPECIAL_INVOICE_INPUT)
from core.tax_executor import render_workpaper
from core.taxpayer import taxpayer_fingerprint
from core.unified_vat import ROWS, UNIFIED_TITLE
from core.workspace import dump_rulebook, parse_rulebook, save_workspace_rulebook, workspace_key
from test_small_vat import workbook
from test_unified_vat import book, detailed_general

PERIODS = ("2026M09", "2026M10", "2026M11", "2026M12")
OUTPUTS = (10000, 9000, 13500, 8500)
INPUTS = (14000, 4000, 8800, 12000)
OPENINGS = (0, 4000, 0, 0)
REVENUES = (110000, 180000, 130000, 145000)
NEXT = "2027M01"
AFTER_NEXT = "2027M02"
PROJECT = Path(__file__).resolve().parents[1]
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PREPAY_CODE = "2221.09.03"
PREPAY_CREDIT_NAME = "应交税费-本期抵减预缴税额"
OPENING_BALANCE_CODE = "2221.08"


def ledger_xlsx(period, sales, output, gross_input):
    return workbook("科目余额表", [
        ["期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"],
        [period, "6001.01", "主营业务收入", 0, sales],
        [period, "2221.01.01", "增值税销项税额", 0, output],
        [period, "2221.01.02", "增值税进项税额", gross_input, 0],
    ])


def ledger(*args):
    return parse_ledger("余额表.xlsx", ledger_xlsx(*args))


def ledger_with_opening(period, sales, output, gross_input, opening, *, credit=0, extra=()):
    content = workbook("科目余额表", [
        ["期间", "科目编码", "科目名称", "本期发生额", None, "期初余额", None],
        [None, None, None, "借方", "贷方", "借方余额", "贷方余额"],
        [period, "6001.01", "主营业务收入", 0, sales],
        [period, "2221.01.01", "增值税销项税额", 0, output],
        [period, "2221.01.02", "增值税进项税额", gross_input, 0],
        [period, OPENING_BALANCE_CODE, "应交税费-增值税留抵税额", 0, 0, opening, credit],
        *[[period, code, "应交税费-增值税期末留抵税额", 0, 0, value, 0] for code, value in extra],
    ])
    return parse_ledger("余额表.xlsx", content)


def monthly_quarter(quarter, sales, output, gross_input, opening):
    first_month = (int(quarter[-1]) - 1) * 3 + 1
    total = (sales, output, gross_input)
    monthly = tuple(amount // 3 for amount in total)
    last = tuple(amount - 2 * share for amount, share in zip(total, monthly))
    return [ledger_with_opening(f"{quarter[:4]}M{first_month + i:02d}", *amounts, balance)
            for i, (amounts, balance) in enumerate(zip((monthly, monthly, last), (opening, 9911, 9922)))]


def filing_xlsx(
    period, sales, output, gross_input, opening, *, unified=False, transfer=0, omit_closing=False, prepaid=None,
    available_adjustment=0, export_prepaid=0, payable_override=None,
):
    available = gross_input + opening - transfer
    actual = min(output, available)
    due, closing = output - actual, available - actual
    if unified:
        amounts = {"0A00": sales, "0B01": output, "0B02": gross_input, "0B03": opening,
                   "0B04": transfer, "0B05": available + available_adjustment, "0B06": actual, "0B07": due,
                   "0B08": closing, "0B20": due, "0C02": due}
        if prepaid is not None:
            amounts.update({"0C01": prepaid, "0C02": due - prepaid})
        return book({
            "业务信息表": [["104纳税人资格", "一般纳税人"]],
            "主表": [[UNIFIED_TITLE], [f"税款所属期间：{period}"], ["项目", "栏次", "一般项目本期数"],
                    *[[ROWS[key], key, amount] for key, amount in amounts.items()]],
        })
    amounts = {11: output, 12: gross_input, 13: opening, 14: transfer,
               18: actual, 19: due, 20: closing, 24: due, 34: due}
    if prepaid is not None:
        amounts.update({28: prepaid, 29: export_prepaid, 34: due - prepaid - export_prepaid})
    if payable_override is not None:
        amounts[34] = payable_override
    if omit_closing:
        amounts[20] = None
    return workbook("增值税主表", [
        [VAT_MAIN_TITLE], [f"税款所属时间：{period}"],
        ["项目", "栏次", "一般项目", None, "即征即退项目", None],
        [None, None, "本月数", "本年累计", "本月数", "本年累计"],
        *[[label, code, amounts.get(code, 0), 9999999, 0, 0] for code, label in VAT_MAIN_ROWS.items()],
    ])


def filing(*args, **kwargs):
    return parse_return("已申报.xlsx", filing_xlsx(*args, **kwargs))


def with_special_input(entry, amount, credit=0, *, code="2221.01.08"):
    special = Account(code, "应交增值税-进项税额-已确认抵扣增值税专用发票", Decimal(amount), Decimal(credit))
    return replace(entry, accounts=entry.accounts | {code: special})


def unified_filing_with_special(period, sales, output, gross_input, opening, special):
    workbook = load_workbook(OFFICIAL_VAT_TEMPLATE)
    try:
        main = workbook["主表"]
        annex = workbook["附列资料（二）"]
        main["A2"] = annex["A3"] = f"税款所属期间：{period}"
        available = opening + gross_input
        actual = min(available, output)
        for row, value in {6: sales, 8: output, 9: gross_input, 10: opening, 12: available,
                           13: actual, 14: output - actual, 15: available - actual, 19: output - actual}.items():
            main[f"M{row}"] = value
        annex["D7"], annex["D8"] = gross_input, special
        data = BytesIO()
        workbook.save(data)
        return parse_return("增值税主表及进项附表.xlsx", data.getvalue())
    finally:
        workbook.close()


def with_prepayment(entry, amount, name=PREPAY_CREDIT_NAME, *, code=PREPAY_CODE, debit=0):
    account = Account(code, name, Decimal(debit), Decimal(amount))
    return replace(entry, accounts={**entry.accounts, code: account})


class VATPrepaymentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        periods = ("2027M01", "2027M02", "2027M03", "2027M04")
        historical = list(zip(periods, REVENUES, OUTPUTS, (2600, 7400, 4350, 5200)))
        payments = (210, 980, 630, 140)
        cls.ledgers = [with_prepayment(ledger(*row), payment) for row, payment in zip(historical, payments)]
        cls.filings = [filing(*row, 0, unified=True, prepaid=payment) for row, payment in zip(historical, payments)]
        cls.rules = compile_company_rules(cls.ledgers, cls.filings, offline=True)
        cls.current = ledger("2027M05", 198000, 10000, 2800)

    def test_verified_prepayment_generates_payment_fields_from_current_ledger_only(self):
        rules = parse_rulebook(dump_rulebook(self.rules).encode())
        rule = next(rule for rule in rules[0].rules if rule.field == VAT_PREPAYMENT.key)
        self.assertEqual(rule.formula, "a_2221_09_03_credit")
        item = execute_company([with_prepayment(self.current, 320)], rules).drafts[0]
        amounts = {line.field: line.amount for line in item.draft.lines}
        self.assertEqual(amounts["vat_due"], 7200)
        self.assertEqual(amounts[VAT_PREPAYMENT.key], 320)
        self.assertEqual(amounts[VAT_PAYABLE], 6880)
        self.assertIn(f"{PREPAY_CODE} {PREPAY_CREDIT_NAME}", render_workpaper(item.draft, item.rules))
        actual = filing("2027M05", 198000, 10000, 2800, 0, unified=True, prepaid=320)
        self.assertTrue(compare_filed(item.draft, [actual]).reconciled)
        exported = draft_xlsx(item.draft, item.rules.source_layouts)
        with BytesIO(exported) as data:
            workbook = load_workbook(data, data_only=True)
            try:
                rows = {label.split()[0]: value for _, _, label, value, _ in
                        workbook["新版增值税主表填报对照"].iter_rows(min_row=2, values_only=True)}
                self.assertEqual((rows["0B20"], rows["0C01"], rows["0C02"]), (7200, 320, 6880))
                prefilled = workbook["新版增值税主表预填"]
                self.assertEqual(prefilled["B3"].value, "2027-05-01 至 2027-05-31")
                amounts = {row[2]: row[3:] for row in prefilled.iter_rows(min_row=6, max_row=prefilled.max_row - 1,
                                                                          values_only=True)}
                self.assertEqual(amounts["0B20"], (7200, None))
                self.assertEqual(amounts["0C01"], (320, None))
                self.assertEqual(amounts["0C02"], (6880, None))
                self.assertEqual(amounts["0B08"], (0, None))
                self.assertEqual(amounts["0B04"], (None, None))
                self.assertEqual(amounts["0D01"], (None, "—"))
                official = workbook[OFFICIAL_VAT_MAIN]
                self.assertEqual(official["A2"].value, "税款所属期间：2027-05-01 至 2027-05-31")
                self.assertEqual(official["M4"].value, "一般项目本期数")
                self.assertIn("M19:Q19", official.merged_cells)
                self.assertEqual(official["L21"].value, "0C02=0B20-0C01")
                self.assertEqual([official[key].value for key in ("M19", "M20", "M21")], [7200, 320, 6880])
                self.assertEqual([official[key].value for key in ("M11", "M22", "R19")], [None, None, None])
                self.assertIn("$A$1:$R$24", official.print_area)
                for sheet in workbook.worksheets:
                    if sheet != official:
                        workbook.remove(sheet)
                isolated = BytesIO()
                workbook.save(isolated)
                with self.assertRaisesRegex(ValueError, "申报草稿"):
                    parse_return("仅含官方样式的主表.xlsx", isolated.getvalue())
            finally:
                workbook.close()
        with self.assertRaisesRegex(ValueError, "申报草稿"):
            parse_return("独立已申报主表.xlsx", exported)

    def test_missing_negative_and_over_limit_credit_leaves_payment_fields_blank(self):
        for current in (self.current, with_prepayment(self.current, -1), with_prepayment(self.current, 7201)):
            with self.subTest(current=current):
                draft = execute_company([current], self.rules).drafts[0].draft
                amounts = {line.field: line.amount for line in draft.lines}
                self.assertEqual(amounts["vat_due"], 7200)
                self.assertIsNone(amounts[VAT_PREPAYMENT.key])
                self.assertIsNone(amounts[VAT_PAYABLE])
                self.assertTrue(any(alert.code == "VAT_PREPAYMENT_REVIEW" for alert in draft.alerts))
        with self.assertRaisesRegex(ValueError, "0C01.*超出"):
            filing("2027M05", 198000, 10000, 2800, 0, unified=True, prepaid=7201)

    def test_zero_prepayment_requires_explicit_history_and_does_not_infer_nonzero_offsets(self):
        ledgers = [with_prepayment(entry, 0) for entry in self.ledgers]
        forms = [replace(item, amounts=item.amounts | {VAT_PREPAYMENT.key: Decimal(0),
                                                       VAT_PAYABLE: item.amounts["vat_due"]}) for item in self.filings]
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, forms, offline=True)).encode())
        rule = next(rule for rule in rules[0].rules if rule.field == VAT_PREPAYMENT.key)
        self.assertTrue(all(check.expected == check.calculated == 0 for check in rule.backtest))
        other = "2221.09.04"
        zero = with_prepayment(with_prepayment(self.current, 0), 0, "预交增值税", code=other)
        for current, expected in (
            (with_prepayment(self.current, 0), (0, 7200)),
            (self.current, (None, None)),
            (with_prepayment(self.current, 300), (None, None)),
            (with_prepayment(self.current, 0, debit=50), (None, None)),
        ):
            with self.subTest(expected=expected, current=current):
                item, = execute_company([current], rules).drafts
                amounts = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual((amounts[VAT_PREPAYMENT.key], amounts[VAT_PAYABLE]), expected)
                with BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)) as content:
                    workbook = load_workbook(content, data_only=True)
                    self.assertEqual(tuple(workbook[OFFICIAL_VAT_MAIN][cell].value for cell in ("M20", "M21")), expected)
                    workbook.close()
        drift = execute_company([with_prepayment(zero, 300, "预交增值税", code=other)], rules).drafts[0].draft
        self.assertTrue(any(alert.code == "VAT_PREPAYMENT_REVIEW" and other in alert.message for alert in drift.alerts))
        self.assertIsNone(next(line.amount for line in drift.lines if line.field == VAT_PAYABLE))
        missing_first = replace(ledgers[0], accounts={code: item for code, item in ledgers[0].accounts.items()
                                                     if code != PREPAY_CODE})
        for books in ([missing_first, *ledgers[1:]],
                      [with_prepayment(item, 0, code=other) for item in ledgers],
                      [with_prepayment(item, 25, "预交增值税", code=other) for item in ledgers]):
            unresolved, = compile_company_rules(books, forms, offline=True)
            self.assertNotIn(VAT_PREPAYMENT.key, {rule.field for rule in unresolved.rules})

    def test_prepayment_rule_disallows_transforming_the_verified_account(self):
        ruleset = self.rules[0]
        modified = ruleset.model_copy(update={"rules": [
            rule.model_copy(update={"formula": f"{rule.formula} * 2"}) if rule.field == VAT_PREPAYMENT.key else rule
            for rule in ruleset.rules
        ]})
        with self.assertRaisesRegex(ValueError, "专用科目"):
            dump_rulebook((modified,))

    def test_payment_only_and_ambiguous_accounts_do_not_compile(self):
        for mode in ("预交增值税", "未抵减预缴增值税", "duplicate"):
            with self.subTest(mode=mode):
                historical = []
                for entry in self.ledgers:
                    payment = entry.accounts[PREPAY_CODE].credit
                    historical.append(with_prepayment(
                        entry, payment, PREPAY_CREDIT_NAME if mode == "duplicate" else mode,
                        code="2221.09.04" if mode == "duplicate" else PREPAY_CODE,
                    ))
                rules = compile_company_rules(historical, self.filings, offline=True)
                self.assertNotIn(VAT_PREPAYMENT.key, {rule.field for rule in rules[0].rules})
                self.assertIn("vat_prepayment_unverified", rules[0].historical_unmapped_fields)

    def test_legacy_main_uses_verified_payment_account_to_prefill_rows_28_and_34(self):
        history = [("2026M01", 91000, 7100, 2800), ("2026M02", 137000, 9500, 4800),
                   ("2026M03", 113000, 12300, 5100), ("2026M04", 168000, 14800, 8300)]
        payments = (210, 0, 630, 140)
        export_account = Account("2221.09.06", "应交税费-出口开具专用缴款书预缴税额", Decimal(0), Decimal(0))

        def add_export_account(entry, amount=0):
            return replace(entry, accounts=entry.accounts | {export_account.code: replace(export_account, debit=Decimal(amount))})

        ledgers = [add_export_account(with_prepayment(ledger(*row), payment)) for row, payment in zip(history, payments)]
        returns = [filing(*row, 0, prepaid=payment) for row, payment in zip(history, payments)]
        self.assertEqual([item.amounts[VAT_PREPAYMENT.key] for item in returns], list(payments))
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, returns, offline=True)).encode())
        learned = next(rule for rule in rules[0].rules if rule.field == VAT_PREPAYMENT.key)
        self.assertEqual(learned.formula, "a_2221_09_03_credit")
        period, sales, output, inputs = "2026M05", 198000, 10000, 2800
        current = add_export_account(ledger(period, sales, output, inputs))
        valid = with_prepayment(current, 320)
        for case, entry in (("有效", valid), ("科目缺失", current), ("超额", with_prepayment(current, 7201)),
                            ("反向发生额", with_prepayment(current, 320, debit=40)),
                            ("出口预缴", add_export_account(valid, 20))):
            with self.subTest(case=case):
                item, = execute_company([entry], rules).drafts
                amounts = {line.field: line.amount for line in item.draft.lines}
                confirmed = (320, 6880) if case == "有效" else (None, None)
                self.assertEqual((amounts[VAT_PREPAYMENT.key], amounts[VAT_PAYABLE]), confirmed)
                workbook = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
                try:
                    sheet = workbook["旧版一般纳税人主表预填"]
                    values = {code: amount for _, code, amount, *_ in sheet.iter_rows(
                        min_row=7, max_row=47, values_only=True,
                    )}
                    self.assertEqual((values[24], values[28], values[29], values[34]), (7200, confirmed[0], None, confirmed[1]))
                finally:
                    workbook.close()
                if case == "有效":
                    actual = filing(period, sales, output, inputs, 0, prepaid=320)
                    self.assertTrue(compare_filed(item.draft, [actual]).reconciled)
        with self.assertRaisesRegex(ValueError, "第 24、28、34 栏.*不一致"):
            filing(period, sales, output, inputs, 0, prepaid=320, payable_override=6800)
        exports = filing(period, sales, output, inputs, 0, prepaid=320, export_prepaid=20)
        self.assertNotIn(VAT_PREPAYMENT.key, exports.amounts)
        self.assertEqual(exports.amounts["vat_main_row_29"], 20)

        reversed_history = [with_prepayment(ledgers[0], payments[0], debit=10), *ledgers[1:]]
        unverified, = compile_company_rules(reversed_history, returns, offline=True)
        self.assertIn("vat_prepayment_unverified", unverified.historical_unmapped_fields)

        switched = add_export_account(with_prepayment(ledger("2027M01", sales, output, inputs), 320))
        item, = execute_company([switched], rules, filed_balances={"2026M12": Decimal(0)}).drafts
        amounts = {line.field: line.amount for line in item.draft.lines}
        self.assertEqual(amounts["vat_due"], 7200)
        self.assertIsNone(amounts[VAT_PAYABLE])
        self.assertTrue(any(alert.code == "VAT_PREPAYMENT_REVIEW" for alert in item.draft.alerts))


class VATCarryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ledgers = [ledger(*args) for args in zip(PERIODS, REVENUES, OUTPUTS, INPUTS)]
        cls.filed = [filing(*args) for args in zip(PERIODS, REVENUES, OUTPUTS, INPUTS, OPENINGS)]
        cls.rules = compile_company_rules(cls.ledgers, cls.filed, offline=True)

    def test_learn_opening_balance_and_estimate_a_gap_without_prefilling_reliant_fields(self):
        ledgers = [ledger_with_opening(*row) for row in zip(PERIODS, REVENUES, OUTPUTS, INPUTS, OPENINGS)]
        rules = compile_company_rules(ledgers, self.filed, offline=True)
        rules = parse_rulebook(dump_rulebook(rules).encode("utf-8"))
        evidence = rules[0].vat_opening_evidence
        self.assertEqual(evidence.account, OPENING_BALANCE_CODE)
        self.assertEqual([check.calculated for check in evidence.backtest], list(OPENINGS))
        current = ledger_with_opening(AFTER_NEXT, 175000, 10000, 1000, 2500)
        item, = execute_company([current], rules).drafts
        draft = item.draft
        amounts = {line.field: line.amount for line in draft.lines}
        self.assertEqual((amounts["vat_carry_opening"], amounts["vat_input_tax"], amounts["vat_due"]), (2500, 3500, 6500))
        self.assertIn("VAT_OPENING_LEDGER_ONLY", {alert.code for alert in draft.alerts})
        report = render_workpaper(draft, item.rules)
        self.assertIn("2027M02 2221.08 期初借方余额", report)
        self.assertIn("2027M01 已申报期末留抵", report)
        with BytesIO(draft_xlsx(draft, item.rules.source_layouts)) as content:
            exported = load_workbook(content, data_only=True)
            rows = {row[2]: row[3] for row in exported["新版增值税主表预填"].iter_rows(min_row=6, values_only=True)}
            self.assertEqual(tuple(rows[key] for key in ("0B01", "0B02", "0B03", "0B05", "0B06", "0B07", "0B08")),
                             (10000, 1000, None, None, None, None, None))
            exported.close()

        matched, = execute_company([current], rules, filed_balances={NEXT: Decimal(2500)}).drafts
        self.assertNotIn("VAT_OPENING_LEDGER_ONLY", {alert.code for alert in matched.draft.alerts})
        self.assertEqual(next(line.amount for line in matched.draft.lines if line.field == "vat_due"), 6500)
        conflicted, = execute_company([current], rules, filed_balances={NEXT: Decimal(2250)}).drafts
        self.assertIn("VAT_OPENING_LEDGER_DIFF", {alert.code for alert in conflicted.draft.alerts})
        self.assertIsNone(next(line.amount for line in conflicted.draft.lines if line.field == "vat_due"))
        first = ledger_with_opening(NEXT, 175000, 10000, 1000, 3000)
        conflicted, = execute_company([first], rules).drafts
        self.assertIn("VAT_OPENING_LEDGER_DIFF", {alert.code for alert in conflicted.draft.alerts})
        self.assertIsNone(next(line.amount for line in conflicted.draft.lines if line.field == "vat_due"))

    def test_opening_requires_a_unique_changing_match_and_explicit_numeric_debit_balance(self):
        pair = list(zip(PERIODS, REVENUES, OUTPUTS, INPUTS, OPENINGS))
        duplicate = [ledger_with_opening(*row, extra=(("2221.09", row[-1]),)) for row in pair]
        self.assertIsNone(compile_company_rules(duplicate, self.filed, offline=True)[0].vat_opening_evidence)
        altered = [ledger_with_opening(*row) for row in pair[:-1]]
        altered.append(ledger_with_opening(*pair[-1][:-1], 1))
        self.assertIsNone(compile_company_rules(altered, self.filed, offline=True)[0].vat_opening_evidence)
        for opening, credit in ((None, None), (100, 1), (-1, 0), ("=1+2", 0), ("无记录", 0)):
            with self.subTest(opening=opening, credit=credit):
                item = ledger_with_opening(AFTER_NEXT, 175000, 10000, 1000, opening, credit=credit)
                self.assertEqual(item.opening_balances, {})
        explicit_zero = ledger_with_opening(AFTER_NEXT, 175000, 10000, 1000, 0, credit=None)
        self.assertEqual(explicit_zero.opening_balances, {OPENING_BALANCE_CODE: Decimal(0)})

    def test_cumulative_ledger_uses_opening_only_in_the_first_period_of_the_year(self):
        january = replace(ledger_with_opening(NEXT, 100000, 10000, 2000, 3500), cumulative=True)
        february = replace(ledger_with_opening(AFTER_NEXT, 275000, 20000, 3000, 3500), cumulative=True)
        prepared, pending = prepare_cumulative_ledgers([january, february], {})
        self.assertFalse(pending)
        self.assertEqual(prepared[0].opening_balances, {OPENING_BALANCE_CODE: Decimal(3500)})
        self.assertEqual(prepared[1].opening_balances, {})
        with TemporaryDirectory() as directory:
            path = Path(directory) / "cumulative.json"
            remember_cumulative(path, [january, february])
            saved = {item.period: item for item in load_cumulative(path)}
            self.assertEqual(saved[NEXT].opening_balances, january.opening_balances)
            self.assertFalse(saved[AFTER_NEXT].opening_balances)

    def test_quarterly_carry_uses_only_the_first_month_after_reopening_cache(self):
        quarters = tuple(f"2026Q{n}" for n in range(1, 5))
        history = list(zip(quarters, REVENUES, OUTPUTS, INPUTS, OPENINGS))
        raw = [month for row in history for month in monthly_quarter(*row)]
        filed = [filing(*row) for row in history]
        rules = compile_company_rules(raw, filed, offline=True)
        self.assertEqual(rules[0].vat_opening_evidence.account, OPENING_BALANCE_CODE)
        self.assertEqual([check.calculated for check in rules[0].vat_opening_evidence.backtest], list(OPENINGS))
        april, may, june = monthly_quarter("2027Q2", 175000, 10000, 1000, 2500)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "months.json"
            remember_months(path, [april, may], rules)
            supporting = load_months(path, rules)
            item, = execute_company([june], rules, supporting_months=supporting).drafts
            self.assertEqual(item.draft.period, "2027Q2")
            self.assertEqual(next(line.amount for line in item.draft.lines if line.field == "vat_due"), 6500)
            self.assertIn("2027M04 2221.08 期初借方余额", render_workpaper(item.draft, item.rules))

            corrected_april = replace(april, opening_balances={})
            remember_months(path, [corrected_april], rules)
            item, = execute_company([june], rules, supporting_months=load_months(path, rules)).drafts
            self.assertIsNone(next(line.amount for line in item.draft.lines if line.field == "vat_due"))
            self.assertTrue(any("缺少紧邻上期 2027Q1" in alert.message for alert in item.draft.alerts))

    def test_active_carry_consumes_explicit_previous_period_and_matches_new_form(self):
        rules = parse_rulebook(dump_rulebook(self.rules).encode("utf-8"))
        self.assertEqual(rules[0].source_layouts, [VAT_GENERAL_LEGACY])
        self.assertEqual(rules[0].vat_filed_closing, 3500)
        current = ledger(NEXT, 198000, 10000, 2000)
        item = execute_company([current], rules).drafts[0]
        draft = item.draft
        amounts = {line.field: line.amount for line in draft.lines}
        self.assertEqual(amounts, {
            "vat_carry_output": 10000, "vat_current_input": 2000, "vat_carry_opening": 3500,
            "vat_input_tax": 5500, "vat_due": 4500, "vat_carry_closing": 0,
        })
        self.assertIn("2026M12 已申报期末留抵", render_workpaper(draft, item.rules))
        reference = load_workbook(BytesIO(draft_xlsx(draft, item.rules.source_layouts)), data_only=True)
        self.assertEqual(reference["新版增值税主表填报对照"]["D4"].value, 3500)
        self.assertEqual(reference["新版增值税主表填报对照"]["D6"].value, 4500)
        sheet = reference["新版增值税主表预填"]
        rows = {row[2]: row[3] for row in sheet.iter_rows(min_row=6, values_only=True)}
        self.assertEqual((rows["0B05"], rows["0B20"], rows["0C01"], rows["0C02"]), (5500, 4500, None, None))
        reference.close()
        actual = filing(NEXT, 198000, 10000, 2000, 3500, unified=True)
        comparison = compare_filed(draft, [actual])
        self.assertEqual(comparison.counts, {"一致": 6, "草稿待补": 1})

    def test_excel_prefills_only_current_taxpayer_with_verified_rule_identity(self):
        identifier = "91310000123456789A"
        name = "仿真当前贸易企业"
        fingerprint = taxpayer_fingerprint(identifier)
        current = ledger_xlsx(NEXT, 198000, 10000, 2000)

        def identified(label=name, number=identifier):
            source = load_workbook(BytesIO(current))
            source.active.insert_rows(1, amount=2)
            source.active["A1"] = f"编制单位：{label} 会计期间：{NEXT}"
            source.active["A2"] = "纳税人识别号"
            source.active["B2"] = number
            output = BytesIO()
            source.save(output)
            source.close()
            return parse_ledger(f"余额表{NEXT}.xlsx", output.getvalue())

        bound = (self.rules[0].model_copy(update={"taxpayer": fingerprint}),)
        rules = parse_rulebook(dump_rulebook(bound).encode("utf-8"))
        self.assertNotIn(identifier, dump_rulebook(rules))
        item = execute_company([identified()], rules).drafts[0]
        with TemporaryDirectory() as directory:
            path = Path(directory)
            write_draft(path, item.draft, item.rules)
            for extension in ("json", "md"):
                exported = next(path.glob(f"*.{extension}")).read_text(encoding="utf-8")
                self.assertNotIn(identifier, exported)
                self.assertNotIn(name, exported)
            book = load_workbook(next(path.glob("*.xlsx")), data_only=True)
            sheet = book["新版增值税主表预填"]
            self.assertEqual((sheet["B4"].value, sheet["E4"].value), (name, identifier))
            self.assertEqual(book[OFFICIAL_VAT_MAIN]["A3"].value, f"纳税人名称（公章）：{name}")
            book.close()
        for entry, book_rules in ((identified(), self.rules), (ledger(NEXT, 198000, 10000, 2000), rules)):
            result = execute_company([entry], book_rules).drafts[0]
            self.assertIsNone(result.draft.taxpayer_identity)
        literal = execute_company([identified(label="=1+1")], rules).drafts[0]
        book = load_workbook(BytesIO(draft_xlsx(literal.draft, literal.rules.source_layouts)))
        cell = book["新版增值税主表预填"]["B4"]
        self.assertEqual((cell.value, cell.data_type), ("=1+1", "s"))
        book.close()
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            execute_company([identified(number="91310000123456789B")], rules)

    def test_known_adjustment_account_blocks_main_totals_when_it_starts_posting(self):
        code = "2221.01.03"

        def with_transfer(item, amount):
            transfer = Account(code, "应交税费-应交增值税-进项税额转出", Decimal(0), Decimal(amount))
            return replace(item, accounts=item.accounts | {code: transfer})

        history = [with_transfer(item, 0) for item in self.ledgers]
        rules = compile_company_rules(history, self.filed, offline=True)
        current = with_transfer(ledger(NEXT, 198000, 10000, 2000), 300)
        draft = execute_company([current], rules).drafts[0].draft
        self.assertFalse(any(alert.code == "NEW_ACCOUNT" for alert in draft.alerts))
        self.assertTrue(any(alert.code == "VAT_CARRY_REVIEW" and code in alert.message for alert in draft.alerts))
        self.assertIsNone(next(line.amount for line in draft.lines if line.field == "vat_due"))
        book = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
        sheet = book["新版增值税主表预填"]
        rows = {row[2]: row[3] for row in sheet.iter_rows(min_row=6, values_only=True)}
        self.assertEqual((rows["0B05"], rows["0B20"], rows["0C01"], rows["0C02"]), (None,) * 4)
        book.close()

    def test_unified_accepts_reconciled_available_amount_and_rejects_inconsistent_import(self):
        actual = filing(NEXT, 198000, 10000, 2000, 3500, unified=True, transfer=300)
        self.assertEqual(actual.amounts["vat_due"], 4800)
        with self.assertRaisesRegex(ValueError, "0B02 至 0B05"):
            filing(NEXT, 198000, 10000, 2000, 3500, unified=True, transfer=300, available_adjustment=100)

    def test_official_input_appendix_reconciles_its_totals_with_general_and_refund_columns(self):
        workbook = load_workbook(OFFICIAL_VAT_TEMPLATE)
        self.addCleanup(workbook.close)
        main = workbook["主表"]
        annex = workbook["附列资料（二）"]
        main["A2"] = annex["A3"] = f"税款所属期间：{NEXT}"
        for row, amount in {6: 198000, 8: 10000, 9: 2000, 10: 3500, 11: 300, 12: 5200,
                            13: 5200, 14: 4800, 15: 0, 19: 4800}.items():
            main[f"M{row}"] = amount

        def read():
            data = BytesIO()
            workbook.save(data)
            return parse_return("申报记录.xlsx", data.getvalue()).amounts

        annex["D7"], annex["C25"] = 2000, 300
        self.assertEqual(read()["vat_due"], 4800)
        for address, bad, code in (("D7", 2150, "2A00"), ("C25", 305, "2B00")):
            with self.subTest(code=code):
                safe = annex[address].value
                annex[address] = bad
                with self.assertRaisesRegex(ValueError, code):
                    read()
                annex[address] = safe
        annex["A3"] = f"税款所属期间：{AFTER_NEXT}"
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            read()
        annex["A3"] = f"税款所属期间：{NEXT}"
        annex["D7"], annex["C25"] = 2150, 320
        main["R9"] = annex["C46"] = 150
        main["R11"] = annex["C47"] = 20
        self.assertEqual(read()["vat_unified_refund_project"], 1)
        annex["C47"] = 10
        with self.assertRaisesRegex(ValueError, "0B04 即征即退列与进项附表 2C02"):
            read()

    def test_learns_special_invoice_input_and_guards_the_current_appendix(self):
        periods = ("2027M01", "2027M02", "2027M03", "2027M04")
        data = zip(periods, REVENUES, OUTPUTS, INPUTS, OPENINGS, (7650, 1100, 4700, 9300))
        records = list(data)
        ledgers = [with_special_input(ledger(*row[:4]), row[-1]) for row in records]
        filings = [unified_filing_with_special(*row) for row in records]
        key = VAT_SPECIAL_INVOICE_INPUT.key
        rules = compile_company_rules(ledgers, filings, offline=True)
        rules = parse_rulebook(dump_rulebook(rules).encode("utf-8"))
        saved = next(rule for rule in rules[0].rules if rule.field == key)
        self.assertEqual(saved.formula, "a_2221_01_08_debit")
        incomplete = [*filings[:-1], replace(filings[-1], amounts={
            name: value for name, value in filings[-1].amounts.items() if name != key
        })]
        ambiguous = [with_special_input(item, row[-1], code="2221.01.09") for item, row in zip(ledgers, records)]
        credited = [*ledgers[:-1], with_special_input(ledgers[-1], records[-1][-1], credit=1)]
        for accounts, forms in ((ledgers, incomplete), (ambiguous, filings), (credited, filings)):
            rejected, = compile_company_rules(accounts, forms, offline=True)
            self.assertIn(key, rejected.unresolved_fields)
        without_appendix = [filing(*row[:-1], unified=True) for row in records]
        replacement = compile_company_rules(ledgers, without_appendix, offline=True)
        with TemporaryDirectory() as folder:
            root = Path(folder)
            key_workspace = workspace_key("专票回归")
            save_workspace_rulebook(root, key_workspace, rules)
            before = (root / key_workspace / "rules.json").read_bytes()
            with self.assertRaisesRegex(ValueError, "专用发票进项税额缺少可验证的历史来源"):
                save_workspace_rulebook(root, key_workspace, replacement)
            self.assertEqual((root / key_workspace / "rules.json").read_bytes(), before)

        current = ledger("2027M05", 198000, 10000, 2000)
        for account, expected in ((with_special_input(current, 1400), 1400),
                                  (with_special_input(current, 0), 0),
                                  (with_special_input(current, 2100), None),
                                  (with_special_input(current, 1400, credit=10), None), (current, None)):
            with self.subTest(expected=expected, accounts=account.accounts.keys()):
                item, = execute_company([account], rules).drafts
                values = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual((values[key], values["vat_due"]), (expected, 4500))
                workbook = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)))
                try:
                    sheet = workbook[OFFICIAL_VAT_INPUTS]
                    self.assertEqual((sheet["D7"].value, sheet["C8"].value, sheet["D8"].value, sheet["D9"].value),
                                     (2000, None, expected, None))
                finally:
                    workbook.close()
                if expected is not None:
                    actual = unified_filing_with_special("2027M05", 198000, 10000, 2000, 3500, expected)
                    self.assertTrue(compare_filed(item.draft, [actual]).reconciled)

    def test_exact_transfer_account_rolls_forward_and_reconciles_new_form(self):
        code = "2221.01.03"

        def with_transfer(item, amount, debit=0):
            adjustment = Account(code, "应交税费-应交增值税-进项税额转出", Decimal(debit), Decimal(amount))
            return replace(item, accounts=item.accounts | {code: adjustment})

        history, filings, opening = [], [], 0
        for args, transfer in zip(zip(PERIODS, REVENUES, OUTPUTS, INPUTS), (550, 0, 640, 200)):
            history.append(with_transfer(ledger(*args), transfer))
            form = filing(*args, opening, transfer=transfer)
            self.assertEqual(form.amounts[VAT_INPUT_TRANSFER.key], transfer)
            filings.append(form)
            opening = form.amounts["vat_carry_closing"]
        compiled = compile_company_rules(history, filings, offline=True)
        rules = parse_rulebook(dump_rulebook(compiled).encode("utf-8"))
        self.assertEqual(rules[0].vat_filed_closing, 3300)
        self.assertEqual(next(rule.formula for rule in rules[0].rules if rule.field == VAT_INPUT_TRANSFER.key),
                         "a_2221_01_03_credit")
        account_book = ledger(NEXT, 198000, 10000, 2000)
        actual = filing(NEXT, 198000, 10000, 2000, 3300, unified=True, transfer=300)
        for entry, transfer, available, due in (
            (with_transfer(account_book, 300), 300, 5000, 5000), (with_transfer(account_book, 0), 0, 5300, 4700),
            (account_book, None, None, None), (with_transfer(account_book, -10), None, None, None),
            (with_transfer(account_book, 5301), None, None, None),
            (with_transfer(account_book, 300, debit=1), None, None, None),
        ):
            with self.subTest(transfer=transfer, due=due):
                draft = execute_company([entry], rules).drafts[0].draft
                amounts = {line.field: line.amount for line in draft.lines}
                self.assertEqual((amounts[VAT_INPUT_TRANSFER.key], amounts["vat_due"]), (transfer, due))
                book = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
                sheet = book["新版增值税主表预填"]
                rows = {row[2]: row[3] for row in sheet.iter_rows(min_row=6, values_only=True)}
                self.assertEqual((rows["0B04"], rows["0B05"], rows["0B20"]), (transfer, available, due))
                annex = book[OFFICIAL_VAT_INPUTS]
                self.assertEqual(annex["A3"].value, "税款所属期间：2027-01-01 至 2027-01-31")
                self.assertIn("复核后填报", annex["A1"].value)
                self.assertEqual((annex["D7"].value, annex["C25"].value),
                                 (2000, transfer) if due is not None else (None, None))
                self.assertEqual((annex["C7"].value, annex["D8"].value, annex["C26"].value,
                                  annex["C46"].value), (None,) * 4)
                book.close()
                if transfer == 300:
                    comparison = compare_filed(draft, [actual])
                    self.assertEqual(next(row.status for row in comparison.rows if row.field == VAT_INPUT_TRANSFER.key), "一致")
                    self.assertIn(f"{code} 应交税费", render_workpaper(draft, rules[0]))
        with TemporaryDirectory() as directory:
            state = Path(directory) / "filed.json"
            saved = save_filed_carry(state, rules[0], actual)
            self.assertEqual((saved.period, saved.opening, saved.closing), (NEXT, 3300, 0))
        for ambiguous in ([replace(item, accounts=item.accounts | {"2221.01.08": replace(
            item.accounts[code], code="2221.01.08",
        )}) for item in history], [with_transfer(item, item.accounts[code].credit, debit=1) for item in history]):
            fallback = compile_company_rules(ambiguous, filings, offline=True)[0]
            self.assertIsNone(fallback.vat_filed_closing)
            self.assertIn("vat_input_transfer_unverified", fallback.historical_unmapped_fields)

    def test_legacy_prefill_uses_verified_carry_and_keeps_final_payment_blank(self):
        historical = [f"2026M{month:02}" for month in range(8, 12)]
        ledgers = [replace(item, period=period) for item, period in zip(self.ledgers, historical)]
        forms = [replace(item, period=period) for item, period in zip(self.filed, historical)]
        rules = compile_company_rules(ledgers, forms, offline=True)
        item = execute_company([ledger("2026M12", 198000, 10000, 2000)], rules).drafts[0]
        book = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
        try:
            sheet = book["旧版一般纳税人主表预填"]
            values = {code: amount for _, code, amount, *_ in sheet.iter_rows(min_row=7, max_row=47, values_only=True)
                      if amount is not None}
            self.assertEqual(values, {11: 10000, 12: 2000, 13: 3500, 18: 5500, 19: 4500, 20: 0})
        finally:
            book.close()

    def test_legacy_sales_and_carry_rules_can_run_together_and_reconcile(self):
        service_code = "6001.02"

        def entry(period, goods, services, inputs, *, output_override=None):
            goods_tax = Decimal(goods) * Decimal("0.13")
            service_tax = Decimal(services) * Decimal("0.06")
            tax = goods_tax + service_tax
            account_book = ledger(period, goods, tax if output_override is None else output_override, inputs)
            account_book = replace(account_book, accounts=account_book.accounts | {
                service_code: Account(service_code, "咨询收入", Decimal(0), Decimal(services)),
            })
            sales = Return(period, {"vat_goods_sales": Decimal(goods), "vat_goods_output": goods_tax,
                                    "vat_service_sales": Decimal(services), "vat_service_output": service_tax},
                           frozenset({VAT_SALES_LEGACY}))
            return account_book, sales, tax

        ledgers, forms, opening = [], [], Decimal(0)
        figures = ((80000, 35000, 23000), (111000, 39000, 7000), (93000, 54000, 16000), (105000, 29000, 22000))
        for month, (goods, services, inputs) in enumerate(figures, start=1):
            period = f"2026M{month:02}"
            account_book, sales, tax = entry(period, goods, services, inputs)
            ledgers.append(account_book)
            forms.extend((filing(period, goods + services, tax, inputs, opening), sales))
            opening = max(Decimal(inputs) + opening - tax, Decimal(0))
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, forms, offline=True)).encode())
        sales_fields = {spec.key for spec in VAT_LEGACY_SALES_FORM}
        self.assertLessEqual(sales_fields, {rule.field for rule in rules[0].rules})
        old_rule = rules[0].model_copy(update={"rules": [rule for rule in rules[0].rules if rule.field not in sales_fields]})
        self.assertEqual(parse_rulebook(dump_rulebook((old_rule,)).encode()), (old_rule,))

        for override in (None, 20000):
            with self.subTest(override=override):
                current, _, output = entry("2026M05", 125000, 46000, 2500, output_override=override)
                item = execute_company([current], rules).drafts[0]
                amounts = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual(amounts["vat_goods_sales"], 125000)
                self.assertEqual(amounts["vat_service_sales"], 46000)
                if override is None:
                    self.assertEqual(amounts["vat_due"], output - 2500 - opening)
                else:
                    self.assertIsNone(amounts["vat_due"])
                    self.assertTrue(any("销售附表合计不一致" in alert.message for alert in item.draft.alerts))
                book = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
                try:
                    appendix = book["旧版增值税销售附表预填"]
                    self.assertEqual(appendix["K8"].value, 125000 if override is None else None)
                    self.assertEqual(book["旧版一般纳税人主表预填"]["C17"].value, output if override is None else None)
                finally:
                    book.close()

    def test_switch_from_legacy_fills_and_compares_new_sales_at_verified_rates(self):
        service_code, other_code = "6001.02", "6051.01"

        def entry(period, goods, services, inputs, *, output_difference=0, other=0):
            amounts = {"vat_goods_sales": Decimal(goods), "vat_goods_output": Decimal(goods) * Decimal("0.13"),
                       "vat_service_sales": Decimal(services), "vat_service_output": Decimal(services) * Decimal("0.06")}
            output = amounts["vat_goods_output"] + amounts["vat_service_output"]
            account_book = ledger(period, goods, output + output_difference, inputs)
            account_book = replace(account_book, accounts=account_book.accounts | {
                service_code: Account(service_code, "咨询收入", Decimal(0), Decimal(services)),
                other_code: Account(other_code, "其他业务收入", Decimal(0), Decimal(other)),
            })
            return account_book, Return(period, amounts, frozenset({VAT_SALES_LEGACY})), output

        ledgers, forms, opening = [], [], Decimal(0)
        figures = ((80000, 35000, 23000), (111000, 39000, 7000), (93000, 54000, 16000), (105000, 29000, 22000))
        for period, (goods, services, inputs) in zip(PERIODS, figures):
            monthly, sales, output = entry(period, goods, services, inputs)
            ledgers.append(monthly)
            forms.extend((filing(period, goods + services, output, inputs, opening), sales))
            opening = max(Decimal(inputs) + opening - output, Decimal(0))
        rules = compile_company_rules(ledgers, forms, offline=True)
        current, _, _ = entry(NEXT, 125000, 46000, 2500)
        item, = execute_company([current], rules).drafts
        columns = {line.field: line.amount for line in item.draft.lines}
        self.assertEqual([columns[field] for field in ("vat_unified_sales", "vat_unified_sales_13", "vat_unified_sales_6",
                                                        "vat_unified_output_13", "vat_unified_output_6")],
                         [171000, 125000, 46000, 16250, 2760])
        excel = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
        try:
            self.assertEqual([excel[OFFICIAL_VAT_SALES][cell].value for cell in ("L8", "M8", "L9", "M9")],
                             [125000, 16250, 46000, 2760])
            self.assertEqual(excel[OFFICIAL_VAT_MAIN]["M6"].value, 171000)
        finally:
            excel.close()

        filed = parse_return("新版已申报.xlsx", detailed_general(NEXT, 125000, 46000, 2500))
        report = compare_filed(item.draft, [filed])
        self.assertEqual({row.field for row in report.rows if row.status == "一致" and row.field.startswith("vat_unified_")},
                         {"vat_unified_sales", "vat_unified_sales_13", "vat_unified_sales_6", "vat_unified_output_13",
                          "vat_unified_output_6"})
        self.assertFalse({"vat_goods_sales", "vat_service_sales", "vat_goods_output", "vat_service_output"}
                         & {row.field for row in report.rows})
        changed = parse_return("新版已申报.xlsx", detailed_general(NEXT, 126000, 45000, 2500))
        changed_report = compare_filed(item.draft, [changed])
        self.assertEqual({row.field for row in changed_report.rows
                          if row.status == "金额有差异" and row.field.startswith("vat_unified_")},
                         {"vat_unified_sales_13", "vat_unified_sales_6", "vat_unified_output_13", "vat_unified_output_6"})
        main_only = parse_return("新版主表.xlsx", filing_xlsx(NEXT, 171000, 19010, 2500, opening, unified=True))
        missing = compare_filed(item.draft, [main_only])
        self.assertTrue(any(row.field == "vat_unified_sales_13" and row.status == "申报栏位缺失" for row in missing.rows))

        for values, expected_alert in (({"other": 1000}, "REVENUE_ACCOUNT_ACTIVATED"),
                                       ({"output_difference": 200}, "VAT_LEGACY_SALES_BRIDGE_REVIEW")):
            with self.subTest(values=values):
                current, _, _ = entry(NEXT, 125000, 46000, 2500, **values)
                item, = execute_company([current], rules).drafts
                self.assertIn(expected_alert, {alert.code for alert in item.draft.alerts})
                self.assertNotIn("vat_unified_sales", {line.field for line in item.draft.lines})

    def test_more_inputs_than_output_create_new_balance_with_zero_due(self):
        current = ledger(NEXT, 198000, 10000, 14000)
        draft = execute_company([current], self.rules).drafts[0].draft
        computed = {line.field: line.amount for line in draft.lines}
        self.assertEqual(computed["vat_input_tax"], 10000)
        self.assertEqual(computed["vat_due"], 0)
        self.assertEqual(computed["vat_carry_closing"], 7500)

    def test_main_only_history_with_zero_credit_supports_first_positive_carry(self):
        inputs = (2600, 7400, 4350, 5200)
        historical = list(zip(PERIODS, REVENUES, OUTPUTS, inputs))
        ledgers = [ledger(*row) for row in historical]
        returns = [filing(*row, 0) for row in historical]
        rules = compile_company_rules(ledgers, returns, offline=True)
        self.assertEqual(rules[0].source_layouts, [VAT_GENERAL_LEGACY])
        self.assertEqual(rules[0].vat_filed_closing, 0)
        self.assertFalse(rules[0].unresolved_fields)

        current = ledger(NEXT, 198000, 10000, 14000)
        item = execute_company([current], parse_rulebook(dump_rulebook(rules).encode())).drafts[0]
        amounts = {line.field: line.amount for line in item.draft.lines}
        self.assertEqual(amounts["vat_current_input"], 14000)
        self.assertEqual(amounts["vat_input_tax"], 10000)
        self.assertEqual(amounts["vat_due"], 0)
        self.assertEqual(amounts["vat_carry_opening"], 0)
        self.assertEqual(amounts["vat_carry_closing"], 4000)
        self.assertIn("2026M12 已申报期末留抵", render_workpaper(item.draft, item.rules))
        exported = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
        sheet = exported["新版增值税主表填报对照"]
        self.assertEqual(sheet["D3"].value, 14000)
        self.assertEqual(sheet["D7"].value, 4000)
        exported.close()
        actual = filing(NEXT, 198000, 10000, 14000, 0, unified=True)
        report = compare_filed(item.draft, [actual])
        self.assertEqual(report.counts, {"一致": 6, "草稿待补": 1})

        incomplete = filing(*historical[-1], 0, omit_closing=True)
        unsupported = compile_company_rules(ledgers, [*returns[:-1], incomplete], offline=True)
        self.assertIsNone(unsupported[0].vat_filed_closing)
        self.assertIn("vat_due", unsupported[0].unresolved_fields)

    def test_zero_input_history_does_not_turn_into_a_constant_no_credit_rule(self):
        historical = list(zip(PERIODS, REVENUES, OUTPUTS, [0] * len(PERIODS)))
        ledgers = [ledger(*row) for row in historical]
        forms = [filing(*row, 0) for row in historical]
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, forms, offline=True)).encode())
        self.assertEqual(rules[0].vat_filed_closing, 0)
        trained_input = next(rule for rule in rules[0].rules if rule.field == "vat_current_input")
        self.assertEqual(trained_input.formula, "a_2221_01_02_debit")
        no_input, = execute_company([ledger(NEXT, 198000, 10000, 0)], rules).drafts
        computed = {line.field: line.amount for line in no_input.draft.lines}
        self.assertEqual((computed["vat_current_input"], computed["vat_due"]), (0, 10000))
        for books in ([ledger(*row[:-1], 10) for row in historical],
                      [replace(item, accounts={code: account for code, account in item.accounts.items()
                                               if code != "2221.01.02"}) for item in ledgers]):
            self.assertIn("vat_current_input", compile_company_rules(books, forms, offline=True)[0].unresolved_fields)
        current = ledger(NEXT, 198000, 10000, 1700)
        item = execute_company([current], rules).drafts[0]
        amounts = {line.field: line.amount for line in item.draft.lines}
        self.assertEqual(amounts["vat_carry_output"], 10000)
        self.assertIsNone(amounts["vat_current_input"])
        self.assertIsNone(amounts["vat_due"])
        self.assertTrue(any("历史仅验证零进项" in alert.message for alert in item.draft.alerts))
        with BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)) as content:
            workbook = load_workbook(content, data_only=True)
            self.assertIsNone(workbook[OFFICIAL_VAT_MAIN]["M9"].value)
            self.assertIsNone(workbook[OFFICIAL_VAT_MAIN]["M14"].value)
            workbook.close()

    def test_unified_zero_credit_combines_sales_and_first_positive_carry(self):
        periods = ("2027M01", "2027M02", "2027M03", "2027M04")
        following = "2027M05"
        historical = list(zip(periods, REVENUES, OUTPUTS, (2600, 7400, 4350, 5200)))
        ledgers = [ledger(*row) for row in historical]
        filings = [filing(*row, 0, unified=True) for row in historical]
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, filings, offline=True)).encode())
        self.assertEqual(rules[0].vat_filed_closing, 0)
        self.assertFalse(rules[0].unresolved_fields)
        current = ledger(following, 198000, 10000, 14000)
        item = execute_company([current], rules).drafts[0]
        actual = filing(following, 198000, 10000, 14000, 0, unified=True)
        self.assertTrue(compare_filed(item.draft, [actual]).reconciled)
        workbook = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
        try:
            rows = {label.split()[0]: value for _, _, label, value, _ in
                    workbook["新版增值税主表填报对照"].iter_rows(min_row=2, values_only=True)}
            self.assertEqual(rows["0A00"], 198000)
            self.assertEqual(rows["0B03"], 0)
            self.assertEqual(rows["0B07"], 0)
            self.assertEqual(rows["0B08"], 4000)
        finally:
            workbook.close()

        # During the upgrade, rules saved before combined sales and carry remain usable.
        previous = rules[0].model_copy(update={
            "rules": [rule for rule in rules[0].rules if rule.field != "vat_unified_sales"],
        })
        restored = parse_rulebook(dump_rulebook((previous,)).encode())
        earlier_item = execute_company([current], restored).drafts[0]
        earlier_amounts = {line.field: line.amount for line in earlier_item.draft.lines}
        self.assertEqual(earlier_amounts["vat_carry_closing"], 4000)
        self.assertNotIn("vat_unified_sales", earlier_amounts)

    def test_skipped_period_and_renamed_account_block_due(self):
        current = ledger("2027M02", 198000, 10000, 2000)
        draft = execute_company([current], self.rules).drafts[0].draft
        self.assertIsNone(next(line.amount for line in draft.lines if line.field == "vat_due"))
        self.assertTrue(any(alert.code == "VAT_CARRY_REVIEW" and "2027M01" in alert.message for alert in draft.alerts))
        accounts = dict(current.accounts)
        key = "2221.01.02"
        accounts[key] = replace(accounts[key], name="性质待复核")
        renamed = execute_company([replace(current, period=NEXT, accounts=accounts)], self.rules).drafts[0].draft
        self.assertIsNone(next(line.amount for line in renamed.lines if line.field == "vat_due"))

    def test_discontinuous_or_adjusted_returns_cannot_enable_carry_profile(self):
        changes = (
            filing(PERIODS[-1], REVENUES[-1], OUTPUTS[-1], INPUTS[-1], 71),
            filing(PERIODS[-1], REVENUES[-1], OUTPUTS[-1], INPUTS[-1], 0, transfer=100),
        )
        for change in changes:
            with self.subTest(change=change):
                rules = compile_company_rules(self.ledgers, [*self.filed[:-1], change], offline=True)
                self.assertIsNone(rules[0].vat_filed_closing)
                self.assertIn("vat_due", rules[0].unresolved_fields)
                self.assertIn("vat_carry_unverified", rules[0].historical_unmapped_fields)
        new_forms = [filing(*args, unified=True)
                     for args in zip(PERIODS, REVENUES, OUTPUTS, INPUTS, OPENINGS)]
        rules = compile_company_rules(self.ledgers, new_forms, offline=True)
        self.assertEqual(rules[0].vat_filed_closing, Decimal("3500.00"))
        self.assertEqual(rules[0].source_layouts, [VAT_GENERAL_UNIFIED])

    def test_register_filed_balance_without_mutating_rules_or_using_draft_amount(self):
        rules = self.rules[0]
        january = ledger(NEXT, 198000, 10000, 2000)
        february = ledger(AFTER_NEXT, 175000, 10000, 1000)
        def amounts(draft):
            return {line.field: line.amount for line in draft.lines}

        with TemporaryDirectory() as directory:
            path = Path(directory) / "filed-vat-carry.json"
            jan_draft, feb_draft = execute_company([january, february], self.rules).drafts
            self.assertEqual(amounts(jan_draft.draft)["vat_carry_closing"], 0)
            self.assertIsNone(amounts(feb_draft.draft)["vat_due"])
            with self.assertRaises(ValueError):
                generated = draft_xlsx(jan_draft.draft, rules.source_layouts)
                save_filed_carry(path, rules, parse_return("草稿.xlsx", generated))
            self.assertFalse(path.exists())
            rules_before = dump_rulebook(self.rules)
            filed = filing(NEXT, 198000, 10000, 14000, 3500, unified=True)
            saved = save_filed_carry(path, rules, filed)
            self.assertEqual(saved.closing, 7500)
            original = path.read_bytes()
            self.assertEqual(save_filed_carry(path, rules, filed), saved)
            self.assertEqual(path.read_bytes(), original)
            history = load_filed_carry(path, rules)
            draft = execute_company([february], self.rules, filed_balances=history.balances).drafts[0].draft
            self.assertEqual(amounts(draft)["vat_carry_opening"], 7500)
            self.assertEqual(amounts(draft)["vat_due"], 1500)
            self.assertIn(f"{NEXT} 已申报期末留抵", render_workpaper(draft, rules))
            stale = load_filed_carry(path, rules.model_copy(update={"vat_filed_closing": Decimal(3501)}))
            self.assertTrue(stale.stale)
            self.assertFalse(stale.balances)
            self.assertEqual(dump_rulebook(self.rules), rules_before)

    def test_rejects_gaps_adjustments_and_wrong_opening_and_allows_latest_correction(self):
        rules = self.rules[0]
        with TemporaryDirectory() as directory:
            path = Path(directory) / "filed-vat-carry.json"
            invalid = (
                (filing(AFTER_NEXT, 175000, 10000, 1000, 3500, unified=True), "断档"),
                (filing(NEXT, 198000, 10000, 14000, 3499, unified=True), "不一致"),
                (filing(NEXT, 198000, 10000, 14000, 3500, unified=True, transfer=100), "可勾稽"),
            )
            for form, message in invalid:
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                    save_filed_carry(path, rules, form)
                self.assertFalse(path.exists())
            january = filing(NEXT, 198000, 10000, 14000, 3500, unified=True)
            save_filed_carry(path, rules, january)
            save_filed_carry(path, rules, filing(NEXT, 198000, 10000, 12000, 3500, unified=True))
            self.assertEqual(load_filed_carry(path, rules).newest.closing, 5500)
            save_filed_carry(path, rules, filing(AFTER_NEXT, 175000, 10000, 1000, 5500, unified=True))
            valid = path.read_bytes()
            with self.assertRaisesRegex(ValueError, "早于"):
                save_filed_carry(path, rules, january)
            self.assertEqual(path.read_bytes(), valid)

    def test_filed_carry_rejects_other_company_even_with_matching_anchor(self):
        raw = "91310000000000001A"
        fingerprint = taxpayer_fingerprint(raw)
        company_a = self.rules[0].model_copy(update={"taxpayer": fingerprint})
        company_b = self.rules[0].model_copy(update={"taxpayer": taxpayer_fingerprint("91310000000000001B")})
        january = filing(NEXT, 198000, 10000, 14000, 3500, unified=True)
        february = ledger(AFTER_NEXT, 175000, 10000, 1000)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "filed-vat-carry.lock"
            save_filed_carry(path, self.rules[0], january)
            legacy = json.loads(path.read_bytes())
            legacy.pop("taxpayer")
            path.write_text(json.dumps(legacy), encoding="utf-8")
            self.assertEqual(load_filed_carry(path, self.rules[0]).balances[NEXT], 7500)
            self.assertIn("旧留抵记录缺少企业指纹", load_filed_carry(path, company_a).notice)
            later = filing(AFTER_NEXT, 175000, 10000, 1000, 7500, unified=True)
            with self.assertRaisesRegex(ValueError, "断档"):
                save_filed_carry(path, company_a, later)
            save_filed_carry(path, company_a, replace(january, taxpayer=fingerprint))
            original = path.read_bytes()
            self.assertEqual(json.loads(original)["taxpayer"], fingerprint)
            self.assertNotIn(raw.encode(), original)
            self.assertIn("缺少企业识别号", load_filed_carry(path, self.rules[0]).notice)
            good = load_filed_carry(path, company_a)
            stale = load_filed_carry(path, company_b)
            self.assertFalse(good.stale)
            self.assertIn("属于另一家企业", stale.notice)
            self.assertFalse(stale.balances)
            good_draft = execute_company([february], (company_a,), filed_balances=good.balances).drafts[0].draft
            stale_draft = execute_company([february], (company_b,), filed_balances=stale.balances).drafts[0].draft
            self.assertEqual(next(line.amount for line in good_draft.lines if line.field == "vat_due"), 1500)
            self.assertIsNone(next(line.amount for line in stale_draft.lines if line.field == "vat_due"))
            with self.assertRaisesRegex(ValueError, "企业指纹不匹配"):
                save_filed_carry(path, company_b, january)
            self.assertEqual(path.read_bytes(), original)

    def test_rolling_history_keeps_latest_verified_periods_and_zero_balance(self):
        rules = self.rules[0]
        january = filing(NEXT, 198000, 10000, 2000, 3500, unified=True)
        later = filing(AFTER_NEXT, 175000, 10000, 1000, 0, unified=True)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "filed-vat-carry.json"
            save_filed_carry(path, rules, january)
            for month in range(2, 13):
                save_filed_carry(path, rules, replace(later, period=f"2027M{month:02d}"))
            save_filed_carry(path, rules, replace(later, period="2028M01"))
            history = load_filed_carry(path, rules)
            self.assertEqual(len(history.balances), MAX_SAVED_PERIODS)
            self.assertNotIn(NEXT, history.balances)
            self.assertEqual(history.newest.period, "2028M01")
            draft = execute_company(
                [ledger("2028M02", 175000, 10000, 1000)], self.rules, filed_balances=history.balances,
            ).drafts[0].draft
            self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), 9000)

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_new_session_uses_registered_filing_from_workspace(self):
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"):
            key = workspace_key("默认企业")
            save_workspace_rulebook(Path(directory) / "dev-workspaces", key, self.rules)
            path = Path(directory) / "dev-workspaces" / key / "rules.json"
            rules_data = path.read_bytes()
            app = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            app.file_uploader(key=f"filed_carry_{key}").set_value((
                "已申报增值税主表.xlsx", filing_xlsx(NEXT, 198000, 10000, 14000, 3500, unified=True), XLSX_MIME,
            )).run()
            self.assertFalse((path.parent / "filed-vat-carry.json").exists())
            app.button(key=f"save_filed_carry_{key}").click().run()
            self.assertFalse(app.exception)
            self.assertTrue(any("7,500.00" in item.value for item in app.success))
            fresh = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            self.assertFalse(fresh.file_uploader(key=f"filed_carry_{key}").value)
            fresh.file_uploader(key=f"current_ledger_{key}").set_value([
                ("余额表.xlsx", ledger_xlsx(AFTER_NEXT, 175000, 10000, 1000), XLSX_MIME),
            ]).run()
            self.assertFalse(fresh.exception)
            due = fresh.dataframe[0].value.set_index("栏位").loc["按一般计税方法计算的应纳税额", "金额（元）"]
            self.assertEqual(due, "1,500.00")
            self.assertEqual(path.read_bytes(), rules_data)

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_reuses_compared_filing_for_next_ledger_upload(self):
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"):
            key = workspace_key("默认企业")
            save_workspace_rulebook(Path(directory) / "dev-workspaces", key, self.rules)
            workspace = Path(directory) / "dev-workspaces" / key
            rules_data = (workspace / "rules.json").read_bytes()
            carry_path = workspace / "filed-vat-carry.json"
            current = ("下期余额表.xlsx", ledger_xlsx(AFTER_NEXT, 175000, 10000, 1000), XLSX_MIME)
            app = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            app.file_uploader(key=f"current_ledger_{key}").set_value([
                ("本期余额表.xlsx", ledger_xlsx(NEXT, 198000, 10000, 12000), XLSX_MIME), current,
            ]).run()
            self.assertTrue(any(f"缺少紧邻上期 {NEXT}" in item.value for item in app.error))
            scope = f"{key}_{NEXT}_增值税"
            comparison = f"compare_{scope}"
            confirmation = f"carry_from_comparison_{scope}"
            app.file_uploader(key=comparison).set_value([
                ("期初错误的实报.xlsx", filing_xlsx(NEXT, 198000, 10000, 14000, 4500, unified=True), XLSX_MIME),
            ]).run()
            app.button(key=confirmation).click().run()
            self.assertTrue(any("上期留抵" in item.value and "不一致" in item.value for item in app.error))
            self.assertFalse(carry_path.exists())

            archive = BytesIO()
            with ZipFile(archive, "w") as batch:
                batch.writestr("一月已申报主表.xlsx", filing_xlsx(NEXT, 198000, 10000, 14000, 3500, unified=True))
                batch.writestr("二月已申报主表.xlsx", filing_xlsx(AFTER_NEXT, 175000, 10000, 1000, 7500, unified=True))
            app.file_uploader(key=comparison).set_value([("已申报.zip", archive.getvalue(), "application/zip")]).run()
            self.assertFalse(carry_path.exists())
            self.assertFalse(app.file_uploader(key=f"filed_carry_{key}").value)
            app.button(key=confirmation).click().run()
            self.assertFalse(app.exception)
            self.assertTrue(any("本期已登记期末留抵 7,500.00 元" in item.value for item in app.success))
            self.assertEqual(load_filed_carry(carry_path, self.rules[0]).balances, {NEXT: Decimal(7500)})
            self.assertFalse(any(f"缺少紧邻上期 {NEXT}" in item.value for item in app.error))
            self.assertEqual((workspace / "rules.json").read_bytes(), rules_data)

            fresh = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            fresh.file_uploader(key=f"current_ledger_{key}").set_value([current]).run()
            self.assertFalse(fresh.exception)
            due = fresh.dataframe[0].value.set_index("栏位").loc["按一般计税方法计算的应纳税额", "金额（元）"]
            self.assertEqual(due, "1,500.00")

    def test_cli_record_then_execute_with_current_ledger_only(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            rule_path, state, filed, current = [root / name for name in (
                "rules.json", "filed-vat-carry.json", "filed.xlsx", "ledger.xlsx",
            )]
            rule_path.write_text(dump_rulebook(self.rules), encoding="utf-8")
            filed.write_bytes(filing_xlsx(NEXT, 198000, 10000, 14000, 3500, unified=True))
            current.write_bytes(ledger_xlsx(AFTER_NEXT, 175000, 10000, 1000))
            for args in (
                ("record-vat", "--filed-return", filed),
                ("execute", "--ledger", current, "--output-dir", root),
            ):
                run = subprocess.run(
                    [sys.executable, "-X", "utf8", "cli.py", *args, "--rules", rule_path, "--filed-state", state],
                    cwd=PROJECT, capture_output=True, encoding="utf-8", timeout=30,
                )
                self.assertEqual(run.returncode, 0, run.stderr)
            draft = json.loads((root / f"{AFTER_NEXT}_draft.json").read_text(encoding="utf-8"))
            amounts = {line["field"]: line["amount"] for line in draft["lines"]}
            self.assertEqual(Decimal(amounts["vat_due"]), 1500)
