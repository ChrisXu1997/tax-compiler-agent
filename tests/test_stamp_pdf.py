"""Test historic stamp-duty compilation using synthetic digital PDF forms."""

from dataclasses import replace
from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path
import unittest

from openpyxl import load_workbook

from core.data_io import parse_ledger, parse_return, parse_returns
from core.draft_export import draft_xlsx
from core.filing_verify import compare_filed
from core.filing_workflow import compile_company_rules, execute_company
from core.schema import Account, DRAFT_NOTICE, STAMP_MAIN, STAMP_SOURCE, merge_returns
from core.workspace import dump_rulebook, parse_rulebook
from test_small_vat import workbook

FIXTURES = Path(__file__).with_name("fixtures") / "stamp_pdf"
HISTORY = (("2025Q1", 110000), ("2025Q2", 150000), ("2025Q3", 197500), ("2025Q4", 260000))
CURRENT = ("2026Q1", 311000)


def _ledger_bytes(period, sales):
    booked = Decimal(sales) * Decimal("0.00024")
    return workbook("科目余额表", [
        ["期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"],
        [period, "6001.01", "主营业务收入", 0, sales],
        [period, "6602.09", "管理费用-其他", booked, 0],
    ])


def _parse_pdf(name):
    return parse_return(name, (FIXTURES / name).read_bytes())


class StampPDFTests(unittest.TestCase):
    def test_numbered_source_pdf_compiles_and_compares_without_double_counting_page_totals(self):
        history = parse_returns("历史税源.pdf", (FIXTURES / "numbered_source_2025_history.pdf").read_bytes())
        self.assertEqual([item.period for item in history], [period for period, _ in HISTORY])
        self.assertEqual([item.amounts["stamp_goods_base"] for item in history], [88000, 120000, 158000, 208000])
        self.assertTrue(all(item.source_layouts == {STAMP_SOURCE} for item in history))
        ledgers = [parse_ledger(f"{period}.xlsx", _ledger_bytes(period, sales)) for period, sales in HISTORY]
        rules = compile_company_rules(ledgers, history, offline=True)
        current = parse_ledger(f"{CURRENT[0]}.xlsx", _ledger_bytes(*CURRENT))
        actual = _parse_pdf("numbered_source_2026Q1.pdf")
        self.assertEqual(actual.amounts, {"stamp_goods_base": Decimal("248800"), "stamp_goods_due": Decimal("74.64")})
        item, = execute_company([current], rules).drafts
        self.assertTrue(compare_filed(item.draft, [actual]).passed)
        self.assertEqual(merge_returns(actual, _parse_pdf("2026Q1_main.pdf")).source_layouts, {STAMP_MAIN, STAMP_SOURCE})

    def test_numbered_source_pdf_rejects_incomplete_or_conflicting_pages(self):
        for name, message in (("missing", "页码不完整"), ("order", "不是连续"),
                              ("period", "期间缺失或冲突"), ("header", "列名或顺序与首页不一致")):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, message):
                _parse_pdf(f"numbered_source_{name}.pdf")

    def test_combined_pdf_checks_source_and_main_and_ignores_other_taxes(self):
        source = _parse_pdf("2025Q1_source.pdf")
        main = _parse_pdf("2025Q1_main.pdf")
        combined = _parse_pdf("2025Q1_combined.pdf")
        self.assertEqual(source.source_layouts, {STAMP_SOURCE})
        self.assertEqual(source.amounts, {"stamp_goods_base": Decimal("88000.00")})
        self.assertEqual(main.source_layouts, {STAMP_MAIN})
        self.assertEqual(combined.source_layouts, {STAMP_MAIN, STAMP_SOURCE})
        self.assertEqual(combined.amounts, {"stamp_goods_base": Decimal("88000.00"),
                                           "stamp_goods_due": Decimal("26.40"),
                                           "stamp_goods_remission": Decimal("0.00"),
                                           "stamp_goods_paid": Decimal("0.00"),
                                           "stamp_goods_payable": Decimal("26.40")})
        self.assertEqual(combined, merge_returns(main, source))
        wrong_base = replace(source, amounts={"stamp_goods_base": Decimal("88001.00")})
        with self.assertRaisesRegex(ValueError, "金额不一致"):
            merge_returns(main, wrong_base)

    def test_pdf_history_predicts_next_quarter_and_prefills_stamp_main(self):
        ledgers = [parse_ledger(f"{period}.xlsx", _ledger_bytes(period, sales)) for period, sales in HISTORY]
        returns = [_parse_pdf(f"{period}_main.pdf") for period, _ in HISTORY]
        trained = compile_company_rules(ledgers, [*returns, _parse_pdf("2025Q1_source.pdf")], offline=True)
        rules = parse_rulebook(dump_rulebook(trained).encode())
        self.assertFalse(rules[0].unresolved_fields)
        current = parse_ledger(f"{CURRENT[0]}.xlsx", _ledger_bytes(*CURRENT))
        actual = _parse_pdf(f"{CURRENT[0]}_main.pdf")
        for scenario in ("normal", "new_account", "ledger_mismatch"):
            with self.subTest(scenario=scenario):
                ledger = current
                if scenario == "new_account":
                    new = Account("6001.05", "软件著作权转让", Decimal(0), Decimal(18000))
                    ledger = replace(current, accounts={**current.accounts, new.code: new})
                elif scenario == "ledger_mismatch":
                    account = current.accounts["6602.09"]
                    changed = replace(account, debit=account.debit + Decimal("10.00"))
                    ledger = replace(current, accounts=current.accounts | {account.code: changed})
                result = execute_company([ledger], rules).drafts[0]
                comparison = compare_filed(result.draft, [actual])
                self.assertEqual(comparison.counts, {"一致": 2, "草稿待补": 3})
                self.assertFalse(comparison.passed)
                paid = next(row for row in comparison.rows if row.field == "stamp_goods_paid")
                self.assertEqual((paid.draft, paid.filed), (None, Decimal("0.00")))
                self.assertEqual("STAMP_LEDGER_DIFF" in {alert.code for alert in result.draft.alerts},
                                 scenario == "ledger_mismatch")
                output = draft_xlsx(result.draft, result.rules.source_layouts)
                book = load_workbook(BytesIO(output), data_only=True)
                try:
                    expected = (248800, 0.0003, 74.64) if scenario == "normal" else (None, None, None)
                    sheet = book["印花税主表预填"]
                    self.assertEqual(sheet["D4"].value.date(), date(2026, 1, 1))
                    self.assertEqual(sheet["E4"].value.date(), date(2026, 3, 31))
                    amounts = (sheet["F4"].value, sheet["G4"].value, sheet["H4"].value)
                    self.assertEqual(amounts, expected)
                    self.assertEqual([sheet[f"{col}4"].value for col in "IJK"], [None, None, None])
                    source = book["印花税税源预填"]
                    self.assertEqual(source["A1"].value, DRAFT_NOTICE)
                    self.assertEqual(source["G5"].value, "买卖合同")
                    self.assertEqual(source["I5"].value.date(), date(2026, 1, 1))
                    self.assertEqual(source["J5"].value.date(), date(2026, 3, 31))
                    self.assertEqual((source["L5"].value, source["O5"].value), expected[:2])
                    self.assertTrue(all(source[f"{column}5"].value is None for column in "CDEFKMNPQRS"))
                    reference = book["印花税税源填报对照"]
                    self.assertEqual((reference["D2"].value, reference["D3"].value), (expected[0], expected[2]))
                finally:
                    book.close()
                with self.assertRaisesRegex(ValueError, "申报草稿"):
                    parse_return("新一期已申报表.xlsx", output)
