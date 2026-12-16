from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

from core.data_io import parse_ledger, parse_return
from core.draft_export import OFFICIAL_VAT_INPUTS, OFFICIAL_VAT_MAIN, OFFICIAL_VAT_SALES, OFFICIAL_VAT_TEMPLATE, draft_xlsx
from core.filing_verify import compare_filed
from core.filing_workflow import compile_company_rules, execute_company
from core.schema import (
    UNIFIED_GENERAL_RATES, VAT_GENERAL_UNIFIED, VAT_PAYABLE, VAT_PREPAYMENT,
    VAT_SMALL_THRESHOLD_SALES, VAT_SMALL_UNIFIED,
    unified_sales_rates,
)
from core.taxpayer import taxpayer_fingerprint
from core.unified_vat import ROWS
from core.workspace import dump_rulebook, parse_rulebook, save_rulebook
from test_small_vat import tax_form

PERIODS = ("2027Q1", "2027Q2", "2027Q3", "2027Q4")
GOODS = (400000, 530000, 610000, 740000)
SMALL_SALES = (120000, 180000, 240000, 280000)


def book(sheets):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets.items():
        sheet = workbook.create_sheet(title)
        for row in rows:
            sheet.append(row)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def ledger_bytes(period, amount, input_tax=0, *, prepayment=None, duplicate=False):
    rows = [
        ["期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"],
        [period, "6001.01", "主营业务收入", 0, amount],
        [period, "2221.01", "应交增值税-进项税额", input_tax, 0],
    ]
    if prepayment is not None:
        rows.append([period, "2221.07", "应交税费-已抵减预缴增值税", prepayment, 0])
        if duplicate:
            rows.append([period, "2221.08", "应交税费-抵减预缴增值税明细", prepayment, 0])
    return book({"余额表": rows})


def unified_bytes(
    period, amount, *, small=False, input_tax=0, use_threshold=False, prepayment=0,
    threshold_main=None, threshold_appendix=None, special_invoice_sales=0, include_appendix=True,
):
    output = amount * Decimal("0.01" if small else "0.13")
    relief = Decimal(0)
    if use_threshold:
        output = relief = Decimal(0)
    due = output - relief if small else output - Decimal(str(input_tax))
    qualification = "小规模纳税人" if small else "一般纳税人"
    if small:
        main = {"0A00": amount, "0B10": output, "0B11": relief, "0B20": due}
        exempt_sales = (amount if use_threshold else 0) if threshold_appendix is None else threshold_appendix
        appendix = [
            ["附列资料（一）"],
            ["项目及栏次", "7=1+3+5", "8=2+4+6", "11=（9-10）÷（100%+税率或征收率）"],
            ["1Z01", 0, 0, special_invoice_sales],
            ["1Z02", 0, 0, exempt_sales],
            ["1Z03", 0, 0, exempt_sales + special_invoice_sales],
        ]
    else:
        main = {"0A00": amount, "0B01": output, "0B02": input_tax, "0B06": input_tax,
                "0B07": due, "0B20": due}
        appendix = [["附列资料（一）"], ["7=1+3+5", "10=2+4+6"]]
    if prepayment is not None:
        main.update({"0C01": prepayment, "0C02": due - prepayment})
    if threshold_main is not None:
        main["0A00b"] = threshold_main
    rows = [
        ["增值税及附加税费申报表主表"],
        [f"税款所属期间：{period}"],
        ["项目", "栏次", "一般项目本期数", "即征即退项目本期数"],
        *[[ROWS[key.upper()], key, value, 0] for key, value in main.items()],
    ]
    sheets = {
        "封面": [["增值税及附加税费申报表"], [f"税款所属期间：{period}"]],
        "业务信息表": [["增值税及附加税费申报表业务信息表"],
                    ["104纳税人资格", qualification]],
        "主表": rows,
    }
    if include_appendix:
        sheets["附列资料（一）"] = appendix
    return book(sheets)


def detailed_general(period, goods, services, input_tax, *, discrepancy=0, deduction=0, extra=False,
                     appendix_period=None, primary_rate="13"):
    goods_tax = Decimal(goods) * Decimal(primary_rate) / 100
    service_tax = Decimal(services or 0) * Decimal("0.06")
    output = goods_tax + service_tax
    due = output - input_tax
    main = {"0A00": goods + (services or 0) + discrepancy, "0B01": output, "0B02": input_tax, "0B06": input_tax,
            "0B07": due, "0B20": due}
    header = [None] * 5 + [*range(1, 7), "7＝1+3+5", "8＝2+4+6", "9=7+8", 10, "11=（9-10）/100%", "12=11×税率"]
    appendix = [
        ["增值税及附加税费申报表附列资料（一）"], [f"税款所属期间：{appendix_period or period}"], header,
        ["一般计税", "一般项目", "全部业务", f"{primary_rate}%", "1A01", *[None] * 6,
         goods, goods_tax, None, deduction],
    ]
    if services is not None:
        appendix.append([None, None, "全部业务", 0.06, "1A02", *[None] * 6, services, service_tax, None, None])
    if extra:
        appendix.append(["免税", None, None, None, "1G01", 100, *[None] * 10])
    return book({
        "主表": [["增值税及附加税费申报表主表"], [f"税款所属期间：{period}"], ["项目", "栏次", "一般项目本期数"],
                 *[[ROWS[key], key, value] for key, value in main.items()]],
        "附列资料（一）": appendix,
    })


def detailed_ledger(period, goods, services, input_tax, *, vat_override=None, primary_rate="13"):
    output = Decimal(goods) * Decimal(primary_rate) / 100 + Decimal(services or 0) * Decimal("0.06")
    rows = [["期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"],
            [period, "6001.01", "主营收入", 0, goods], [period, "6001.02", "服务收入", 0, services or 0],
            [period, "2221.01", "应交增值税-进项税额", input_tax, 0],
            [period, "2221.02", "应交增值税-销项税额", 0, output if vat_override is None else vat_override]]
    return parse_ledger(f"{period}.xlsx", book({"余额表": rows}))


def _official_main_with_cover(period, sales, gross_input, identifier):
    output = Decimal(sales) * Decimal("0.13")
    book = load_workbook(OFFICIAL_VAT_TEMPLATE)
    sheet = book["主表"]
    sheet["A2"] = f"税款所属期间：{period}"
    for row, value in {
        6: sales, 8: output, 9: gross_input, 10: 0, 11: 0, 12: gross_input,
        13: gross_input, 14: output - gross_input, 15: 0, 19: output - gross_input,
    }.items():
        sheet[f"M{row}"] = value
    cover = book.create_sheet("封面", 0)
    cover["A4"] = f"税款所属期间：{period}"
    cover.merge_cells("A5:E5")
    cover.merge_cells("F5:N5")
    cover["A5"] = "纳税人识别号    \n（统一社会信用代码）："
    cover["F5"] = identifier
    data = BytesIO()
    book.save(data)
    book.close()
    return parse_return("增值税及附加税费申报表.xlsx", data.getvalue())


def native_three_rate_documents(period, sales, gross_input, *, unallocated=0):
    taxes = [amount * rate for amount, rate in zip(sales, UNIFIED_GENERAL_RATES.values())]
    due = sum(taxes) - gross_input
    accounts = book({"余额表": [
        ["期间", "科目编码", "科目名称", "本期借方发生额", "本期贷方发生额"],
        *[[period, f"6001.0{index}", f"主营收入-{rate}%", 0, amount]
          for index, (rate, amount) in enumerate(zip(UNIFIED_GENERAL_RATES, sales), 1)],
        [period, "6001.04", "主营收入-未分类", 0, unallocated],
        [period, "2221.01.01", "增值税销项税额", 0, sum(taxes)],
        [period, "2221.01.02", "增值税进项税额", gross_input, 0],
    ]})
    official = load_workbook(OFFICIAL_VAT_TEMPLATE)
    main, appendix = official["主表"], official["附列资料（一）"]
    main["A2"] = appendix["A3"] = f"税款所属期间：{period}"
    for row, value in {6: sum(sales), 8: sum(taxes), 9: gross_input, 10: 0, 11: 0, 12: gross_input,
                       13: gross_input, 14: due, 15: 0, 19: due}.items():
        main[f"M{row}"] = value
    for row, (rate, amount, tax) in enumerate(zip(UNIFIED_GENERAL_RATES.values(), sales, taxes), 8):
        for column, value in zip("DEFGLMN", (rate, f"1A{row - 7:02d}", amount, tax, amount, tax, amount + tax)):
            appendix[f"{column}{row}"] = value
    declaration = BytesIO()
    official.save(declaration)
    official.close()
    return accounts, declaration.getvalue()


class UnifiedVATTests(unittest.TestCase):
    def test_three_rates_recover_main_total_and_reconcile_current_revenue(self):
        history = zip(PERIODS, ((420000, 210000, 134000), (510000, 289000, 111000),
                                (329000, 263000, 182000), (590000, 194000, 227000)),
                      (37000, 45000, 40000, 53700))
        documents = [native_three_rate_documents(*item) for item in history]
        ledgers = [parse_ledger("余额表.xlsx", ledger) for ledger, _ in documents]
        returns = [parse_return("申报表.xlsx", declaration) for _, declaration in documents]
        rules = compile_company_rules(ledgers, returns, offline=True)
        rules = parse_rulebook(dump_rulebook(rules).encode("utf-8"))
        self.assertTrue(rules[0].uses_vat_sales_sum())
        total = next(rule for rule in rules[0].rules if rule.field == "vat_unified_sales")
        self.assertEqual(total.formula, "f_vat_unified_sales_13 + f_vat_unified_sales_9 + f_vat_unified_sales_6")

        for additional in (0, 1000):
            with self.subTest(additional=additional):
                inputs, actual = native_three_rate_documents("2028Q1", (467000, 229000, 171000), 46900,
                                                             unallocated=additional)
                filing, = execute_company([parse_ledger("本期余额表.xlsx", inputs)], rules).drafts
                lines = {line.field: line for line in filing.draft.lines}
                book = load_workbook(BytesIO(draft_xlsx(filing.draft, filing.rules.source_layouts)), data_only=True)
                try:
                    official = book[OFFICIAL_VAT_SALES]
                    self.assertFalse(official.row_dimensions[10].hidden)
                    if additional:
                        self.assertIsNone(lines["vat_unified_sales"].amount)
                        self.assertIsNone(lines["vat_due"].amount)
                        self.assertTrue(any(alert.code == "UNIFIED_SALES_MISMATCH" for alert in filing.draft.alerts))
                        self.assertTrue(all(official[f"L{row}"].value is None for row in (8, 9, 10)))
                    else:
                        self.assertEqual(lines["vat_unified_sales"].amount, 867000)
                        self.assertEqual({source.ref for source in lines["vat_unified_sales"].sources},
                                         {"f_vat_unified_sales_13", "f_vat_unified_sales_9", "f_vat_unified_sales_6"})
                        self.assertEqual([official[f"L{row}"].value for row in (8, 9, 10)], [467000, 229000, 171000])
                        report = compare_filed(filing.draft, [parse_return("实报.xlsx", actual)])
                        self.assertTrue(report.passed, report.rows)
                finally:
                    book.close()

    def test_official_cover_binds_historical_rules_and_held_out_filing_to_same_company(self):
        taxpayer = "91310000123456789A"
        other = "91310000123456789B"
        gross_inputs = (17500, 25000, 27800, 32600)
        ledgers = [detailed_ledger(period, sales, 0, input_tax)
                   for period, sales, input_tax in zip(PERIODS, GOODS, gross_inputs)]
        returns = [_official_main_with_cover(period, sales, input_tax, taxpayer)
                   for period, sales, input_tax in zip(PERIODS, GOODS, gross_inputs)]
        rules = compile_company_rules(ledgers, returns, offline=True)
        self.assertEqual(rules[0].taxpayer, taxpayer_fingerprint(taxpayer))
        self.assertNotIn(taxpayer, dump_rulebook(rules))
        conflicting = _official_main_with_cover(PERIODS[-1], GOODS[-1], gross_inputs[-1], other)
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            compile_company_rules(ledgers, [*returns[:-1], conflicting], offline=True)

        current_period = "2028Q1"
        current_ledger = detailed_ledger(current_period, 680000, 0, 30500)
        item, = execute_company([current_ledger], parse_rulebook(dump_rulebook(rules).encode("utf-8"))).drafts
        current = _official_main_with_cover(current_period, 680000, 30500, taxpayer)
        self.assertTrue(compare_filed(item.draft, [current]).reconciled)
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            compare_filed(item.draft, [_official_main_with_cover(current_period, 680000, 30500, other)])
        self.assertIsNone(_official_main_with_cover(current_period, 680000, 30500, "□□□□□□□□□□□□□□□□□□").taxpayer)

    def test_small_unified_learns_verified_prepayment_and_exports_payable(self):
        periods = [f"2027M{month:02d}" for month in range(1, 5)]
        history = list(zip(periods, GOODS, (120, 260, 0, 410)))
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, sales, prepayment=credit))
                   for period, sales, credit in history]
        returns = [parse_return(f"{period}.xlsx", unified_bytes(period, sales, small=True, prepayment=credit))
                   for period, sales, credit in history]
        self.assertEqual(returns[0].amounts[VAT_PREPAYMENT.key], 120)
        self.assertEqual(returns[0].amounts[VAT_PAYABLE], 3880)
        rules = compile_company_rules(ledgers, returns, offline=True)
        rules = parse_rulebook(dump_rulebook(rules).encode("utf-8"))
        prepayment = next(rule for rule in rules[0].rules if rule.field == VAT_PREPAYMENT.key)
        self.assertEqual(prepayment.candidate_count, 1)

        period, sales = "2027M05", 450000
        for credit, expected, payable in ((320, 320, 4180), (0, 0, 4500), (None, None, None),
                                          (-1, None, None), (4501, None, None)):
            with self.subTest(credit=credit):
                current = parse_ledger(f"{period}.xlsx", ledger_bytes(period, sales, prepayment=credit))
                item = execute_company([current], rules).drafts[0]
                lines = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual(lines[VAT_PREPAYMENT.key], expected)
                self.assertEqual(lines[VAT_PAYABLE], payable)
                workbook = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
                rows = {row[2]: row[3] for row in workbook["新版增值税主表预填"].iter_rows(min_row=6, values_only=True)}
                self.assertEqual((rows["0C01"], rows["0C02"]), (expected, payable))
                official = workbook[OFFICIAL_VAT_MAIN]
                self.assertEqual([official[cell].value for cell in ("M6", "M17", "M18", "M19", "M20", "M21")],
                                 [450000, 4500, 0, 4500, expected, payable])
                self.assertNotIn(OFFICIAL_VAT_SALES, workbook)
                self.assertNotIn(OFFICIAL_VAT_INPUTS, workbook)
                workbook.close()
                if payable is not None:
                    filed = parse_return(f"{period}.xlsx", unified_bytes(period, sales, small=True, prepayment=credit))
                    self.assertTrue(compare_filed(item.draft, [filed]).reconciled)

        duplicate = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, sales, prepayment=credit, duplicate=True))
                     for period, sales, credit in history]
        incomplete = [*returns[:-1], parse_return(f"{periods[-1]}.xlsx", unified_bytes(
            periods[-1], GOODS[-1], small=True, prepayment=None,
        ))]
        for books, forms in ((duplicate, returns), (ledgers, incomplete)):
            unresolved = compile_company_rules(books, forms, offline=True)[0]
            self.assertNotIn(VAT_PREPAYMENT.key, {rule.field for rule in unresolved.rules})
            self.assertIn("vat_prepayment_unverified", unresolved.historical_unmapped_fields)

    def test_small_unified_zero_prepayment_has_current_account_evidence(self):
        periods = [f"2027M{month:02d}" for month in range(1, 5)]
        ledgers = [parse_ledger("账表.xlsx", ledger_bytes(period, sales, prepayment=0))
                   for period, sales in zip(periods, GOODS)]
        forms = [parse_return("已申报.xlsx", unified_bytes(period, sales, small=True, prepayment=0))
                 for period, sales in zip(periods, GOODS)]
        rules = compile_company_rules(ledgers, forms, offline=True)
        for credit, expected in ((0, (0, 4500)), (100, (None, None))):
            with self.subTest(credit=credit):
                current = parse_ledger("账表.xlsx", ledger_bytes("2027M05", 450000, prepayment=credit))
                item, = execute_company([current], rules).drafts
                amounts = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual((amounts[VAT_PREPAYMENT.key], amounts[VAT_PAYABLE]), expected)
                self.assertEqual(amounts["vat_due"], 4500)

    def test_general_sales_details_train_and_prefill_with_main_reconciliation(self):
        services = (72000, 113000, 104000, 56000)
        inputs = (13000, 12000, 21000, 16000)
        history = list(zip(PERIODS, GOODS, services, inputs))
        ledgers = [detailed_ledger(*item) for item in history]
        declarations = [parse_return(f"{item[0]}.xlsx", detailed_general(*item)) for item in history]
        self.assertEqual(unified_sales_rates(declarations[0].amounts), {"13", "6"})
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, declarations, offline=True)).encode())
        self.assertEqual(unified_sales_rates(item.field for item in rules[0].rules), {"13", "6"})

        current = ("2028Q1", 480000, 186000, 23000)
        for override in (None, 74000):
            with self.subTest(override=override):
                draft = execute_company([detailed_ledger(*current, vat_override=override)], rules).drafts[0].draft
                workbook = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
                try:
                    appendix = workbook["新版增值税销售附表预填"]
                    self.assertEqual(appendix["B3"].value, "2028-01-01 至 2028-03-31")
                    self.assertEqual([appendix[cell].value for cell in ("C5", "D5", "C6", "D6")],
                                     [480000, 62400, 186000, 11160] if override is None else [None] * 4)
                    official = workbook[OFFICIAL_VAT_SALES]
                    self.assertEqual(official["A3"].value, "税款所属期间：2028-01-01 至 2028-03-31")
                    self.assertEqual([official[cell].value for cell in ("D8", "D9")], [0.13, 0.06])
                    self.assertEqual([official[cell].value for cell in ("L8", "M8", "N8", "L9", "M9", "N9")],
                                     [480000, 62400, 542400, 186000, 11160, 197160]
                                     if override is None else [None] * 6)
                    self.assertTrue(all(cell.value is None for row in official["F8:K9"] for cell in row))
                    self.assertTrue(all(cell.value is None for row in official["O8:Q9"] for cell in row))
                    self.assertEqual(official["E8"].value, "1A..")
                    self.assertTrue(official.row_dimensions[10].hidden)
                    if override is None:
                        self.assertGreaterEqual(official.column_dimensions["N"].width, len("542,400.00") + 3)
                        actual = parse_return("2028Q1.xlsx", detailed_general(*current))
                        self.assertTrue(compare_filed(draft, [actual]).reconciled)
                    else:
                        self.assertTrue(any(alert.code == "UNIFIED_SALES_MISMATCH" for alert in draft.alerts))
                        self.assertIsNone(next(line.amount for line in draft.lines if line.field == "vat_due"))
                finally:
                    workbook.close()

    def test_general_sales_import_rejects_mismatch_and_skips_other_business(self):
        args = ("2027Q1", 400000, 72000, 13000)
        with self.assertRaisesRegex(ValueError, "0A00 与销售附表合计不一致"):
            parse_return("2027Q1.xlsx", detailed_general(*args, discrepancy=100))
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_return("2027Q1.xlsx", detailed_general(*args, appendix_period="2027Q2"))
        for scope in ({"deduction": 100}, {"extra": True}):
            with self.subTest(scope=scope):
                declaration = parse_return("2027Q1.xlsx", detailed_general(*args, **scope))
                self.assertFalse(unified_sales_rates(declaration.amounts))
                self.assertEqual(declaration.amounts["vat_unified_sales"], 472000)

    def test_single_rate_holds_through_recompile_and_next_period(self):
        history = list(zip(PERIODS, GOODS, (None,) * 4, (13000, 12000, 21000, 16000)))
        for rate in ("13", "9", "6"):
            with self.subTest(rate=rate), TemporaryDirectory() as folder:
                ledgers = [detailed_ledger(*item, primary_rate=rate) for item in history]
                declarations = [parse_return(f"{item[0]}.xlsx", detailed_general(*item, primary_rate=rate))
                                for item in history]
                rules = compile_company_rules(ledgers, declarations, offline=True)
                path = Path(folder) / "rules.json"
                save_rulebook(path, rules)
                before = path.read_bytes()
                self.assertEqual(unified_sales_rates(item.field for item in rules[0].rules), {rate})
                without_detail = parse_return(f"{PERIODS[-1]}.xlsx", detailed_general(*history[-1],
                                               primary_rate=rate, deduction=100))
                reduced = compile_company_rules(ledgers, [*declarations[:-1], without_detail], offline=True)
                with self.assertRaisesRegex(ValueError, "销售附表的税率覆盖有所退化"):
                    save_rulebook(path, reduced)
                self.assertEqual(path.read_bytes(), before)
                current = detailed_ledger("2028Q1", 480000, None, 18000, primary_rate=rate)
                item = execute_company([current], parse_rulebook(before)).drafts[0]
                book = load_workbook(BytesIO(draft_xlsx(item.draft, rules[0].source_layouts)), data_only=True)
                try:
                    appendix = book["新版增值税销售附表预填"]
                    self.assertEqual(appendix.max_row, 6)
                    self.assertEqual(appendix["C5"].value, 480000)
                    self.assertEqual(appendix["D5"].value, 480000 * int(rate) // 100)
                    official = book[OFFICIAL_VAT_SALES]
                    self.assertEqual(official["L8"].value, 480000)
                    self.assertTrue(all(official.row_dimensions[index].hidden for index in (9, 10)))
                    self.assertFalse(official.row_dimensions[11].hidden)
                finally:
                    book.close()

    def test_general_unified_import_and_export(self):
        inputs = (13000, 18000, 14000, 22000)
        returns = [parse_return(f"{period}.xlsx", unified_bytes(period, amount, input_tax=tax))
                   for period, amount, tax in zip(PERIODS, GOODS, inputs)]
        self.assertEqual(returns[0].source_layouts, {VAT_GENERAL_UNIFIED})
        self.assertEqual(returns[0].amounts["vat_unified_sales"], Decimal("400000.00"))
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount, tax))
                   for period, amount, tax in zip(PERIODS, GOODS, inputs)]
        rules = parse_rulebook(dump_rulebook(compile_company_rules(ledgers, returns, offline=True)).encode())
        self.assertEqual(rules[0].source_layouts, [VAT_GENERAL_UNIFIED])
        current = parse_ledger("2028Q1.xlsx", ledger_bytes("2028Q1", 480000, 15000))
        run = execute_company([current], rules)
        draft = run.drafts[0].draft
        self.assertEqual(draft.period, "2028Q1")
        workbook = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
        sheet = workbook["新版增值税主表填报对照"]
        self.assertEqual(sheet["D2"].value, 480000)
        self.assertEqual(sheet["D3"].value, 62400)
        prefilled = workbook["新版增值税主表预填"]
        self.assertEqual(prefilled["B3"].value, "2028-01-01 至 2028-03-31")
        self.assertEqual((prefilled["D5"].value, prefilled["E5"].value), ("一般项目本期数", "即征即退项目本期数"))
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), 47400)
        self.assertTrue(any(alert.code == "VAT_UNIFIED_REVIEW" for alert in draft.alerts))
        workbook.close()

    def test_small_unified_import_and_threshold_appendix(self):
        history = ("2026Q2", "2026Q3", "2026Q4", "2027Q1")
        returns = [tax_form(period, amount, mode="exempt")
                   for period, amount in zip(history[:3], SMALL_SALES[:3])]
        returns.append(parse_return("2027Q1.xlsx", unified_bytes(
            history[-1], SMALL_SALES[-1], small=True, use_threshold=True, threshold_main=SMALL_SALES[-1],
        )))
        self.assertEqual(returns[-1].source_layouts, {VAT_SMALL_UNIFIED})
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount))
                   for period, amount in zip(history, SMALL_SALES)]
        rules = compile_company_rules(ledgers, returns, offline=True)
        self.assertIn(VAT_SMALL_UNIFIED, rules[0].source_layouts)
        self.assertEqual(rules[0].small_vat_mode, "exempt")
        current = parse_ledger("2027Q2.xlsx", ledger_bytes("2027Q2", 250000))
        draft = execute_company([current], rules).drafts[0].draft
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), 0)
        workbook = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
        self.assertIn("新版小规模增值税主表对照", workbook.sheetnames)
        self.assertEqual(workbook["新版小规模增值税主表对照"]["D2"].value, 250000)
        prefilled = workbook["新版增值税主表预填"]
        rows = {row[2]: row[3] for row in prefilled.iter_rows(min_row=6, values_only=True)}
        self.assertEqual(rows["0A00"], 250000)
        self.assertEqual(rows["0B20"], 0)
        self.assertEqual(rows["0A00B"], 250000)
        self.assertIsNone(rows["0C01"])
        official = workbook[OFFICIAL_VAT_MAIN]
        self.assertEqual((official["M6"].value, official["M19"].value, official["M20"].value), (250000, 0, None))
        annex = workbook[OFFICIAL_VAT_SALES]
        self.assertEqual((annex["E30"].value, annex["P30"].value), ("1Z03", 250000))
        self.assertIsNone(annex["P29"].value)
        self.assertIsNone(annex["P28"].value)
        self.assertIsNone(annex["Q30"].value)
        self.assertIn("复核后填报", annex["A1"].value)
        self.assertNotIn(OFFICIAL_VAT_INPUTS, workbook)
        workbook.close()
        filed = parse_return("2027Q2.xlsx", unified_bytes(
            "2027Q2", 250000, small=True, use_threshold=True, threshold_main=250000, prepayment=None,
        ))
        comparison = compare_filed(draft, [filed])
        row = next(row for row in comparison.rows if row.field == VAT_SMALL_THRESHOLD_SALES)
        self.assertEqual((row.draft, row.filed, row.status), (250000, 250000, "一致"))
        reached = parse_ledger("2027Q2.xlsx", ledger_bytes("2027Q2", 300000))
        review = execute_company([reached], rules).drafts[0].draft
        self.assertIsNone(next(line.amount for line in review.lines if line.field == VAT_SMALL_THRESHOLD_SALES))
        workbook = load_workbook(BytesIO(draft_xlsx(review, rules[0].source_layouts)), data_only=True)
        rows = {row[2]: row[3] for row in workbook["新版增值税主表预填"].iter_rows(min_row=6, values_only=True)}
        self.assertIsNone(rows["0A00B"])
        self.assertIsNone(workbook[OFFICIAL_VAT_SALES]["P30"].value)
        official = workbook[OFFICIAL_VAT_MAIN]
        self.assertEqual((official["M6"].value, official["M19"].value), (None, None))
        workbook.close()

    def test_small_threshold_main_only_keeps_full_exemption_and_rejects_conflicting_annex(self):
        history = ("2026Q2", "2026Q3", "2026Q4", "2027Q1")
        prior = [tax_form(period, amount, mode="exempt") for period, amount in zip(history, SMALL_SALES[:3])]
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount))
                   for period, amount in zip(history, SMALL_SALES)]
        period, amount = history[-1], SMALL_SALES[-1]

        def filed(**options):
            return parse_return(f"{period}.xlsx", unified_bytes(period, amount, small=True, **options))

        main = filed(use_threshold=True, threshold_main=amount, include_appendix=False)
        self.assertEqual(main.amounts[VAT_SMALL_THRESHOLD_SALES], amount)
        rules = compile_company_rules(ledgers, [*prior, main], offline=True)
        self.assertEqual(rules[0].small_vat_mode, "exempt")
        with self.assertRaisesRegex(ValueError, "0A00b 与销售附表 1Z02"):
            filed(use_threshold=True, threshold_main=amount - 100)
        with self.assertRaisesRegex(ValueError, "0A00b 与销售附表 1Z02"):
            filed(use_threshold=True, threshold_main=amount, threshold_appendix=0)
        for uncertain in (
            filed(use_threshold=True, threshold_main=amount - 100, include_appendix=False),
            filed(use_threshold=True, threshold_main=amount, special_invoice_sales=10),
        ):
            rules = compile_company_rules(ledgers, [*prior, uncertain], offline=True)
            self.assertEqual(rules[0].small_vat_mode, "review")

    def test_general_without_carry_stops_historical_zero_input_when_account_starts_posting(self):
        forms = [parse_return("已申报.xlsx", unified_bytes(period, sales, prepayment=None))
                 for period, sales in zip(PERIODS, GOODS)]
        ledgers = [parse_ledger("账表.xlsx", ledger_bytes(period, sales)) for period, sales in zip(PERIODS, GOODS)]
        rules = compile_company_rules(ledgers, forms, offline=True)
        self.assertIsNone(rules[0].vat_filed_closing)
        self.assertEqual(next(rule.formula for rule in rules[0].rules if rule.field == "vat_input_tax"), "0")
        for debit, expected in ((0, (0, 58500)), (500, (None, None))):
            with self.subTest(debit=debit):
                current = parse_ledger("账表.xlsx", ledger_bytes("2028Q1", 450000, input_tax=debit))
                item, = execute_company([current], rules).drafts
                amounts = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual((amounts["vat_input_tax"], amounts["vat_due"]), expected)
                self.assertEqual(any("历史仅验证零进项" in alert.message for alert in item.draft.alerts), bool(debit))

    def test_general_unified_missing_carry_evidence_blocks_a_negative_tax_draft(self):
        inputs = (13000, 18000, 14000, 22000)
        returns = [parse_return(f"{period}.xlsx", unified_bytes(period, amount, input_tax=tax))
                   for period, amount, tax in zip(PERIODS, GOODS, inputs)]
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount, tax))
                   for period, amount, tax in zip(PERIODS, GOODS, inputs)]
        rules = compile_company_rules(ledgers, returns, offline=True)
        self.assertIsNone(rules[0].vat_filed_closing)
        current = parse_ledger("2028Q1.xlsx", ledger_bytes("2028Q1", 100000, 20000))
        draft = execute_company([current], rules).drafts[0].draft
        amounts = {line.field: line.amount for line in draft.lines}
        self.assertEqual(amounts["vat_unified_sales"], 100000)
        self.assertIsNone(amounts["vat_input_tax"])
        self.assertIsNone(amounts["vat_due"])
        self.assertTrue(any(alert.code == "VAT_CARRY_REVIEW" for alert in draft.alerts))

    def test_new_form_rejects_conflicting_qualification_and_inconsistent_formula(self):
        returns = [parse_return(f"{period}.xlsx", unified_bytes(period, amount, small=index == 1))
                   for index, (period, amount) in enumerate(zip(PERIODS, GOODS))]
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount))
                   for period, amount in zip(PERIODS, GOODS)]
        with self.assertRaisesRegex(ValueError, "纳税人类型"):
            compile_company_rules(ledgers, returns, offline=True)
        rows = [["增值税及附加税费申报表主表"],
                ["项目", "栏次", "一般项目本期数"],
                ["全部销售额", "0A00", 1000],
                ["销项税额", "0B01", 100],
                ["实际抵扣税额", "0B06", 20],
                ["按一般计税方法计算的应纳税额", "0B07", 50],
                ["应纳税额合计", "0B20", 70]]
        with self.assertRaisesRegex(ValueError, "0B01、0B06、0B07"):
            parse_return("2027Q1.xlsx", book({
                "业务信息表": [["104纳税人资格", "一般纳税人"]],
                "主表": rows,
            }))

    def test_reduced_rate_rolls_forward_with_net_amount_in_simplified_tax_line(self):
        history = ("2026Q2", "2026Q3", "2026Q4", "2027Q1")
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount))
                   for period, amount in zip(history, GOODS)]
        returns = [tax_form(period, amount) for period, amount in zip(history[:3], GOODS[:3])]
        returns.append(parse_return("2027Q1.xlsx", unified_bytes(history[-1], GOODS[-1], small=True)))
        rules = compile_company_rules(ledgers, returns, offline=True)
        self.assertEqual(rules[0].small_vat_mode, "reduced")
        current = parse_ledger("2027Q2.xlsx", ledger_bytes("2027Q2", 450000))
        draft = execute_company([current], rules).drafts[0].draft
        workbook = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
        sheet = workbook["新版小规模增值税主表对照"]
        self.assertEqual((sheet["D3"].value, sheet["D4"].value, sheet["D5"].value), (4500, 0, 4500))
        workbook.close()

    def test_small_unified_does_not_copy_legacy_relief_into_new_main(self):
        history = ("2026Q1", "2026Q2", "2026Q3", "2026Q4")
        ledgers = [parse_ledger(f"{period}.xlsx", ledger_bytes(period, amount))
                   for period, amount in zip(history, GOODS)]
        returns = [tax_form(period, amount) for period, amount in zip(history, GOODS)]
        rules = compile_company_rules(ledgers, returns, offline=True)
        current = parse_ledger("2027Q1.xlsx", ledger_bytes("2027Q1", 450000))
        draft = execute_company([current], rules).drafts[0].draft
        self.assertTrue(any(alert.code == "VAT_SMALL_FORM_VERSION" for alert in draft.alerts))
        workbook = load_workbook(BytesIO(draft_xlsx(draft, rules[0].source_layouts)), data_only=True)
        sheet = workbook["新版小规模增值税主表对照"]
        self.assertEqual((sheet["D3"].value, sheet["D4"].value, sheet["D5"].value), (4500, 0, 4500))
        self.assertIsNone(sheet["D7"].value)
        official = workbook[OFFICIAL_VAT_MAIN]
        self.assertEqual((official["M17"].value, official["M18"].value, official["M19"].value), (4500, 0, 4500))
        workbook.close()
