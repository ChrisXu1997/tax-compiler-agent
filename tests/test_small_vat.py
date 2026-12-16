from dataclasses import replace
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from core.data_io import parse_ledger, parse_return
from core.draft_export import draft_xlsx
from core.filing_workflow import compile_company_rules, execute_company
from core.official_forms import SMALL_ROWS, VAT_SMALL_TITLE
from core.schema import DRAFT_NOTICE, VAT, VAT_GENERAL_LEGACY, VAT_SMALL_LEGACY, money
from core.workspace import dump_rulebook, load_workspace_rulebook, parse_rulebook, save_workspace_rulebook, workspace_key

PERIODS = ("2025Q2", "2025Q3", "2025Q4", "2026Q1")
CURRENT = "2026Q2"
APP = Path(__file__).resolve().parents[1] / "dev_console.py"
PREFILL_SHEET = "旧版小规模纳税人主表预填"
TAXED = (410000, 540000, 485000, 690000)
EXEMPT = (80000, 125000, 161000, 99000)


def workbook(title, rows):
    book = Workbook()
    book.active.title = title
    for row in rows:
        book.active.append(row)
    output = BytesIO()
    book.save(output)
    book.close()
    return output.getvalue()


def ledger_excel(period, goods, services=0):
    rows = [
        ["期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"],
        [period, "6001.01", "主营业务收入-货物", 0, goods],
        [period, "6001.02", "主营业务收入-服务", 0, services],
    ]
    return workbook("科目余额表", rows)


def ledger(period, goods, services=0):
    return parse_ledger("余额表.xlsx", ledger_excel(period, goods, services))


def tax_excel(period, goods, services=0, *, mode="reduced", prepay=0, mismatch=False):
    inputs = (Decimal(str(goods)), Decimal(str(services)))
    full = tuple(money(value * Decimal("0.03")) for value in inputs)
    relief = tuple(money(value * Decimal("0.02")) for value in inputs)
    empty = (None, None)
    zero = (Decimal(0), Decimal(0))
    dues = tuple(a - b for a, b in zip(full, relief)) if mode == "reduced" else full
    if mode == "exempt":
        dues = zero
    values = {
        1: inputs if mode != "exempt" else empty,
        9: inputs if mode == "exempt" else zero,
        10: inputs if mode == "exempt" else empty,
        15: full if mode != "exempt" else zero,
        16: relief if mode == "reduced" else zero,
        17: full if mode == "exempt" else zero,
        18: full if mode == "exempt" else empty,
        20: dues if not mismatch else (1, dues[1]),
        21: (prepay, 0),
        22: (dues[0] - prepay, dues[1]),
    }
    rows = [
        [VAT_SMALL_TITLE],
        ["税款所属期", period],
        ["分类", "项目", "栏次", "本期数", None, "本年累计", None],
        [None, None, None, "货物及劳务", "服务、不动产和无形资产", "货物及劳务", "服务、不动产和无形资产"],
        *[[None, label, "20=15-16" if index == 20 else index, *values.get(index, empty), 8000000, 9000000]
          for index, label in SMALL_ROWS.items()],
    ]
    return workbook("小规模主表", rows)


def tax_form(period, goods, services=0, **params):
    return parse_return("企业申报.xlsx", tax_excel(period, goods, services, **params))


def learn(mode: str, observations: tuple[int, ...]):
    books = [ledger(period, amount) for period, amount in zip(PERIODS, observations)]
    forms = [tax_form(period, amount, mode=mode) for period, amount in zip(PERIODS, observations)]
    return compile_company_rules(books, forms, offline=True)


def output(books, rules):
    return execute_company(books, rules).drafts[0].draft


def line_amounts(draft):
    return {line.field: line.amount for line in draft.lines}


def prefill_rows(book):
    return {row[1]: row[2:] for row in book[PREFILL_SHEET].iter_rows(min_row=7, values_only=True)
            if isinstance(row[1], int)}


class SmallVATTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.reduced = learn("reduced", TAXED)
        cls.exempt = learn("exempt", EXEMPT)
        cls.full = learn("full", TAXED)

    def test_actual_period_values_are_used_and_one_category_can_be_zero(self):
        form = tax_form("2026Q1", 420000, 70000, prepay=400)
        self.assertEqual(form.amounts["vat_small_goods_sales"], 420000)
        self.assertEqual(form.amounts["vat_small_service_sales"], 70000)
        self.assertEqual(form.amounts["vat_due"], 4900)
        self.assertEqual(form.amounts["vat_small_row_21"], 400)
        self.assertEqual(form.source_layouts, {VAT_SMALL_LEGACY})
        self.assertEqual(self.reduced[0].small_vat_mode, "reduced")
        zero = next(rule for rule in self.reduced[0].rules if rule.field == "vat_small_service_sales")
        self.assertEqual(zero.formula, "0")
        self.assertTrue(all(check.expected == 0 for check in zero.backtest))

    def test_reduced_rule_round_trip_in_workspace_and_official_reference(self):
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            key = workspace_key("仿真小规模企业")
            save_workspace_rulebook(root, key, self.reduced)
            rules = load_workspace_rulebook(root, key)
        draft = output([ledger(CURRENT, 420000)], rules)
        amounts = line_amounts(draft)
        self.assertEqual(amounts["vat_due"], 4200)
        self.assertEqual(amounts["vat_small_gross"], 12600)
        self.assertEqual(amounts["vat_small_relief"], 8400)
        self.assertEqual(set(draft.tax_burden), {VAT})
        self.assertTrue(any(alert.code == "VAT_SMALL_REVIEW" for alert in draft.alerts))
        payload = draft_xlsx(draft, rules[0].source_layouts)
        book = load_workbook(BytesIO(payload), data_only=True)
        self.assertEqual(book["小规模增值税主表核对"]["D6"].value, 4200)
        self.assertEqual(book["小规模增值税主表核对"]["E6"].value, 0)
        self.assertIsNone(book["小规模增值税主表核对"]["D7"].value)
        prefill = book[PREFILL_SHEET]
        self.assertEqual(prefill["A1"].value, DRAFT_NOTICE)
        self.assertEqual(prefill["B3"].value, "2026-04-01 至 2026-06-30")
        rows = prefill_rows(book)
        self.assertEqual(set(rows), set(range(1, 26)))
        for code, value in ((1, 420000), (15, 12600), (16, 8400), (20, 4200)):
            self.assertEqual(rows[code], (value, 0, None, None))
        for code in (2, 3, 10, 21, 22, 23):
            self.assertEqual(rows[code], (None, None, None, None))
        book.close()
        with self.assertRaisesRegex(ValueError, "申报草稿"):
            parse_return("预填草稿.xlsx", payload)

    def test_exempt_and_full_rate_use_distinct_rules(self):
        self.assertEqual(self.exempt[0].small_vat_mode, "exempt")
        self.assertEqual(self.full[0].small_vat_mode, "full")
        draft = output([ledger(CURRENT, 200000)], self.exempt)
        self.assertEqual(line_amounts(draft)["vat_due"], 0)
        book = load_workbook(BytesIO(draft_xlsx(draft, self.exempt[0].source_layouts)), data_only=True)
        self.assertIn("第 10 栏", book["小规模增值税主表核对"]["C2"].value)
        self.assertEqual(book["小规模增值税主表核对"]["D5"].value, 6000)
        rows = prefill_rows(book)
        self.assertEqual(rows[1], (None, None, None, None))
        self.assertEqual(rows[10], (200000, 0, None, None))
        self.assertEqual(rows[18], (6000, 0, None, None))
        book.close()
        taxable = output([ledger(CURRENT, 300000)], self.full)
        self.assertEqual(line_amounts(taxable)["vat_due"], 9000)

    def test_tax_policy_crossing_and_new_sales_are_left_blank(self):
        for rules, goods, services in (
            (self.reduced, Decimal("299999.99"), 0),
            (self.exempt, 300000, 0),
            (self.reduced, 450000, 10),
        ):
            with self.subTest(mode=rules[0].small_vat_mode, amount=goods, services=services):
                draft = output([ledger(CURRENT, goods, services)], rules)
                self.assertIsNone(line_amounts(draft)["vat_due"])
                self.assertTrue(any(alert.code == "VAT_SMALL_REVIEW" for alert in draft.alerts))
                book = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
                self.assertTrue(all(row == (None, None, None, None) for row in prefill_rows(book).values()))
                book.close()

    def test_mixed_history_imports_sales_but_does_not_guess_tax(self):
        amounts = (*TAXED[:2], *EXEMPT[-2:])
        books = [ledger(period, amount) for period, amount in zip(PERIODS, amounts)]
        forms = [tax_form(period, amount, mode="reduced" if index < 2 else "exempt")
                 for index, (period, amount) in enumerate(zip(PERIODS, amounts))]
        rules = compile_company_rules(books, forms, offline=True)
        self.assertEqual(rules[0].small_vat_mode, "review")
        draft = output([ledger(CURRENT, 500000)], rules)
        self.assertEqual(line_amounts(draft)["vat_small_goods_sales"], 500000)
        self.assertIsNone(line_amounts(draft)["vat_due"])

    def test_stale_policy_future_version_and_return_crosscheck(self):
        newer = output([ledger("2027Q1", 400000)], self.reduced)
        self.assertTrue(any(alert.code == "VAT_SMALL_FORM_VERSION" for alert in newer.alerts))
        book = load_workbook(BytesIO(draft_xlsx(newer, self.reduced[0].source_layouts)), data_only=True)
        self.assertNotIn("小规模增值税主表核对", book.sheetnames)
        self.assertNotIn(PREFILL_SHEET, book.sheetnames)
        book.close()
        future = output([ledger("2028Q1", 400000)], self.reduced)
        self.assertIsNone(line_amounts(future)["vat_due"])
        with self.assertRaisesRegex(ValueError, "15、16、20 栏不一致"):
            tax_form("2026Q1", 400000, mismatch=True)

    def test_reject_invalid_stored_zero_and_mixed_taxpayer_types(self):
        rules = self.reduced[0].model_copy(deep=True)
        rule = next(item for item in rules.rules if item.field == "vat_small_service_sales")
        rule.backtest[0].expected = Decimal(1)
        with self.assertRaisesRegex(ValueError, "零发生额规则"):
            parse_rulebook(dump_rulebook((rules,)).encode())
        books = [ledger(period, amount) for period, amount in zip(PERIODS, TAXED)]
        forms = [tax_form(period, amount) for period, amount in zip(PERIODS, TAXED)]
        forms[-1] = replace(forms[-1], source_layouts=frozenset({VAT_GENERAL_LEGACY}))
        with self.assertRaisesRegex(ValueError, "同一纳税人类型"):
            compile_company_rules(books, forms, offline=True)

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_learns_small_scale_from_native_reports(self):
        with TemporaryDirectory() as temporary, patch("core.workspace.WORKSPACE_ROOT", Path(temporary) / "workspaces"), patch(
            "core.rule_compiler.model_configured", return_value=False
        ):
            key = workspace_key("默认企业")
            view = AppTest.from_file(str(APP)).run()
            media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            services = (21000, 46000, 57000, 34000)
            view.file_uploader(key=f"history_ledgers_{key}").set_value([
                (f"{period}_余额表.xlsx", ledger_excel(period, amount, service), media_type)
                for period, amount, service in zip(PERIODS, TAXED, services)
            ])
            view.file_uploader(key=f"history_returns_{key}").set_value([
                (f"{period}_小规模主表.xlsx", tax_excel(period, amount, service), media_type)
                for period, amount, service in zip(PERIODS, TAXED, services)
            ])
            view.button[1].click().run()
            self.assertFalse(view.exception)
            self.assertFalse(view.error)
            view = AppTest.from_file(str(APP)).run()
            self.assertFalse(view.file_uploader(key=f"history_ledgers_{key}").value)
            view.file_uploader(key=f"current_ledger_{key}").set_value([
                (f"{CURRENT}_余额表.xlsx", ledger_excel(CURRENT, 424000, 17000), media_type)
            ]).run()
            self.assertFalse(view.exception)
            self.assertFalse(view.error)
            self.assertTrue(any("按历史验证" in item.value for item in view.info))
            taxes = view.dataframe[0].value.set_index("栏位")
            self.assertEqual(taxes.loc["小规模应纳税额合计", "金额（元）"], "4,410.00")
            filing = view.session_state["draft"].drafts[0]
            book = load_workbook(BytesIO(draft_xlsx(filing.draft, filing.rules.source_layouts)), data_only=True)
            self.assertEqual(prefill_rows(book)[1], (424000, 17000, None, None))
            self.assertEqual(prefill_rows(book)[20], (4240, 170, None, None))
            book.close()
            comparison_upload = next(field for field in view.file_uploader if field.label == "同期已申报税表")
            comparison_upload.set_value([
                (f"{CURRENT}_已申报.xlsx", tax_excel(CURRENT, 424000, 17000), media_type),
            ]).run()
            self.assertFalse(view.exception)
            self.assertTrue(any("实报逐栏对照通过" in item.value for item in view.success))
