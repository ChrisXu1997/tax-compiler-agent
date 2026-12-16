from calendar import monthrange
from dataclasses import replace
from datetime import date
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

from core.data_io import parse_ledger, parse_return
from core.draft_export import draft_xlsx
from core.filing_verify import compare_filed
from core.filing_workflow import compile_company_rules, execute_company
from core.official_forms import STAMP_MAIN_TITLE, VAT_MAIN_TITLE, VAT_SALES_TITLE, VAT_MAIN_ROWS
from core.periods import period_labels
from core.rule_compiler import compile_rules
from core.schema import Account, DRAFT_NOTICE, STAMP, STAMP_MAIN, STAMP_SOURCE, VAT_GENERAL_LEGACY, VAT_SALES_LEGACY, merge_returns
from core.tax_executor import execute, render_workpaper
from core.workspace import dump_rulebook, parse_rulebook, save_rulebook
from mock_data_generator import SALES_CODE, STAMP_EXPENSE_CODE, _quarter


def _book(sheets: dict[str, list]) -> bytes:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets.items():
        sheet = workbook.create_sheet(title)
        for row in rows:
            sheet.append(row)
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _date_range(month: int) -> str:
    end = monthrange(2026, month)[1]
    return f"税款所属时间：自 2026 年 {month} 月 1 日至 2026 年 {month} 月 {end} 日"


def _vat_workbook(month: int, amounts: dict, *, carryover=0) -> bytes:
    outputs = amounts["vat_goods_output"] + amounts["vat_service_output"]
    input_tax = amounts["vat_input_tax"]
    due = amounts["vat_due"]
    main_values = {11: outputs, 12: input_tax - carryover, 13: carryover, 18: input_tax, 19: due, 24: due, 34: due}
    main = [
        [VAT_MAIN_TITLE],
        [_date_range(month)],
        ["项目", "栏次", "一般项目", None, "即征即退项目", None],
        [None, None, "本月数", "本年累计", "本月数", "本年累计"],
        *[[label, f"{line}=11-18" if line == 19 else line,
           main_values.get(line, 0), 99999999, 0, 0] for line, label in VAT_MAIN_ROWS.items()],
    ]
    sales = [
        [VAT_SALES_TITLE],
        [_date_range(month)],
        ["项目及栏次", "序号"],
        [None, None, 1, 2, 3, 4, 5, 6, 7, 8, "9=1+3+5+7", "10=2+4+6+8", "11=9+10", 12],
        ["13%税率的货物及加工修理修配劳务", 1, *[0] * 8,
         amounts["vat_goods_sales"], amounts["vat_goods_output"], 0, None],
        ["6%税率", 5, *[0] * 8, amounts["vat_service_sales"], amounts["vat_service_output"], 0, 0],
    ]
    return _book({"增值税主表": main, "销售附表": sales})


def _stamp_workbook(month: int, amounts: dict, *, with_due=True) -> bytes:
    start, end = date(2026, month, 1), date(2026, month, monthrange(2026, month)[1])
    base, due = amounts["stamp_goods_base"], amounts["stamp_goods_due"]
    headers = ["序号", "税目", "税款所属期起", "税款所属期止", "计税金额", "减免税额"]
    return _book({"印花税税源明细表": [
        headers + (["应纳税额"] if with_due else []),
        [1, "买卖合同", start, end, base / 2, 0] + ([due / 2] if with_due else []),
        [2, "买卖合同", start, end, base / 2, 0] + ([due / 2] if with_due else []),
        [3, "总计", start, end, base, 0] + ([due] if with_due else []),
    ]})


def _stamp_main(month: int, amounts: dict, *, adjustment=0, payment_delta=0) -> bytes:
    start, end = date(2026, month, 1), date(2026, month, monthrange(2026, month)[1])
    return _book({STAMP_MAIN_TITLE: [
        [STAMP_MAIN_TITLE],
        ["税种", "税目", "税款所属期起", "税款所属期止", "计税依据", "应纳税额", "减免税额", "已缴税额",
         "应补（退）税额"],
        ["印花税", "买卖合同", start, end, amounts["stamp_goods_base"] + adjustment,
         amounts["stamp_goods_due"], 5, 3, Decimal(str(amounts["stamp_goods_due"])) - 8 + payment_delta],
        ["城镇土地使用税", "其他", start, end, 999, 999, 0, 0],
    ]})


def _rent_documents(month: int, *, goods: bool, fixed_rent: Decimal | None = None):
    period = f"2026M{month:02d}"
    entries, declarations = _quarter(month - 1, period, {})
    amounts = {row["栏位编码"]: row["申报金额"] for rows in declarations.values() for row in rows}
    base = fixed_rent if fixed_rent is not None else Decimal(70000 + 7000 * month ** 2)
    due = base * Decimal("0.001")
    topics = [("租赁合同", base, due)]
    if goods:
        topics.insert(0, ("买卖合同", amounts["stamp_goods_base"], amounts["stamp_goods_due"]))
    accounts = _book({"余额表": [
        [_date_range(month)], ["科目编号", "科目全称", "借方发生额", "贷方发生额"],
        *[[row["科目编码"], row["科目名称"], row["本期借方发生额"], row["本期贷方发生额"]]
          for row in entries],
        ["6602.88", "管理费用-办公室租金", base, 0],
    ]})
    start, end = date(2026, month, 1), date(2026, month, monthrange(2026, month)[1])
    sources = _book({"印花税税源明细表": [
        ["税目", "税款所属期起", "税款所属期止", "计税金额"],
        *[[label, start, end, basis] for label, basis, _ in topics],
    ]})
    main = _book({STAMP_MAIN_TITLE: [
        [STAMP_MAIN_TITLE],
        ["税种", "税目", "税款所属期起", "税款所属期止", "计税依据", "应纳税额", "减免税额"],
        *[["印花税", label, start, end, basis, assessed, 0] for label, basis, assessed in topics],
    ]})
    return (parse_ledger("账表.xlsx", accounts), parse_return("税源.xlsx", sources),
            parse_return("财行税申报.xlsx", main))


class RentalStampTests(unittest.TestCase):
    def test_constant_rent_learns_exact_account_then_updates_tax_from_new_amount(self):
        history = [_rent_documents(month, goods=False, fixed_rent=Decimal(100000)) for month in range(1, 5)]
        ledgers = [item[0] for item in history]
        returns = [item[2] for item in history]
        rules = compile_company_rules(ledgers, returns, offline=True)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "rules.json"
            save_rulebook(path, rules)
            rules = parse_rulebook(path.read_bytes())
        rule, = rules
        self.assertFalse(rule.unresolved_fields)
        self.assertEqual({item.field: item.formula for item in rule.rules}, {
            "stamp_rent_base": "a_6602_88_debit", "stamp_rent_due": "f_stamp_rent_base * 0.001",
        })
        current, source, main = _rent_documents(5, goods=False, fixed_rent=Decimal(125000))
        filing, = execute_company([current], rules).drafts
        amounts = {line.field: line.amount for line in filing.draft.lines}
        self.assertEqual((amounts["stamp_rent_base"], amounts["stamp_rent_due"]), (125000, 125))
        self.assertEqual(compare_filed(filing.draft, [source, main]).counts, {"一致": 2, "草稿待补": 1})

        duplicate = "6602.89"
        ambiguous = [replace(item, accounts=item.accounts | {
            duplicate: replace(item.accounts["6602.88"], code=duplicate, name="管理费用-仓库租金"),
        }) for item in ledgers]
        unresolved, = compile_company_rules(ambiguous, returns, offline=True)
        self.assertEqual(set(unresolved.unresolved_fields), {"stamp_rent_base", "stamp_rent_due"})

        rounded_match = replace(ledgers[0], accounts=ledgers[0].accounts | {
            "6602.88": replace(ledgers[0].accounts["6602.88"], debit=Decimal("100000.01")),
        })
        unresolved, = compile_company_rules([rounded_match, *ledgers[1:]], returns, offline=True)
        self.assertEqual(set(unresolved.unresolved_fields), {"stamp_rent_base", "stamp_rent_due"})

    def test_learns_rent_from_history_and_generates_next_draft_from_ledger_only(self):
        for goods in (False, True):
            with self.subTest(goods=goods), TemporaryDirectory() as directory:
                history = [_rent_documents(month, goods=goods) for month in range(1, 5)]
                ledgers = [item[0] for item in history]
                returns = [declaration for item in history for declaration in item[1:]]
                rules = compile_company_rules(ledgers, returns, offline=True)
                path = Path(directory) / "rules.json"
                save_rulebook(path, rules)
                rules = parse_rulebook(path.read_bytes())
                ledger, source, filed = _rent_documents(5, goods=goods)
                filing, = execute_company([ledger], rules).drafts
                comparison = compare_filed(filing.draft, [source, filed])
                self.assertEqual(comparison.counts, {"一致": 4, "草稿待补": 2} if goods
                                 else {"一致": 2, "草稿待补": 1})
                amounts = {line.field: line.amount for line in filing.draft.lines}
                self.assertEqual(amounts["stamp_rent_base"], Decimal("245000.00"))
                self.assertEqual(amounts["stamp_rent_due"], Decimal("245.00"))
                self.assertEqual("stamp_goods_due" in amounts, goods)
                self.assertNotIn("stamp_booked", amounts)
                self.assertEqual(filing.draft.tax_burden["印花税"],
                                 (Decimal(245) + amounts.get("stamp_goods_due", 0)) / ledger.revenue())
                book = load_workbook(BytesIO(draft_xlsx(filing.draft, rules[0].source_layouts)), data_only=True)
                try:
                    row = 5 if goods else 4
                    main = book["印花税主表预填"]
                    self.assertEqual((main[f"C{row}"].value, main[f"F{row}"].value,
                                      main[f"G{row}"].value, main[f"H{row}"].value),
                                     ("租赁合同", 245000, 0.001, 245))
                    self.assertIsNone(main[f"I{row}"].value)
                    source_sheet = book["印花税税源预填"]
                    self.assertEqual((source_sheet[f"G{row + 1}"].value, source_sheet[f"L{row + 1}"].value),
                                     ("租赁合同", 245000))
                finally:
                    book.close()

    def test_zero_and_negative_revenue_still_support_rent_rules(self):
        history = [_rent_documents(month, goods=False) for month in range(1, 5)]
        recorded = [item[0] for item in history]
        declarations = [declaration for item in history for declaration in item[1:]]
        low_revenue = [
            replace(ledger, accounts=ledger.accounts | {
                SALES_CODE: replace(ledger.accounts[SALES_CODE], credit=Decimal(0), debit=Decimal(index * 1000)),
            })
            for index, ledger in enumerate(recorded)
        ]
        current, _, _ = _rent_documents(5, goods=False)
        for eligible in (0, 2):
            with self.subTest(positive_revenue_periods=eligible), TemporaryDirectory() as directory:
                ledgers = recorded[:eligible] + low_revenue[eligible:]
                rules = compile_company_rules(ledgers, declarations, offline=True)
                path = Path(directory) / "rules.json"
                save_rulebook(path, rules)
                rules = parse_rulebook(path.read_bytes())
                rule, = rules
                baseline = rule.historical_tax_burden[STAMP]
                if eligible:
                    expected = sum(history[index][2].amounts["stamp_rent_due"] / ledger.revenue()
                                   for index, ledger in enumerate(ledgers[:eligible])) / eligible
                    self.assertEqual(baseline, expected)
                else:
                    self.assertIsNone(baseline)
                rent_due = next(item for item in rule.rules if item.field == "stamp_rent_due")
                self.assertEqual([check.period for check in rent_due.backtest], [ledger.period for ledger in ledgers])

                filing, = execute_company([current], rules).drafts
                draft = filing.draft
                self.assertEqual(next(line.amount for line in draft.lines if line.field == "stamp_rent_due"),
                                 Decimal(245))
                self.assertEqual(draft.tax_burden[STAMP], Decimal(245) / current.revenue())
                codes = {alert.code for alert in draft.alerts}
                self.assertEqual("BURDEN_BASELINE_UNAVAILABLE" in codes, not eligible)
                if not eligible:
                    self.assertNotIn("BURDEN_DRIFT", codes)
                    self.assertIn("无可用基线", render_workpaper(draft, rule))

    def test_missing_or_conflicting_due_and_source_do_not_become_zero(self):
        history = [_rent_documents(month, goods=False) for month in range(1, 5)]
        ledgers = [item[0] for item in history]
        returns = [item[2] for item in history]
        with self.assertRaisesRegex(ValueError, "缺少应纳税额栏位"):
            compile_company_rules(ledgers, [history[0][1], *returns[1:]], offline=True)
        main = returns[0]
        conflicting = replace(main, amounts=main.amounts | {"stamp_rent_base": main.amounts["stamp_rent_base"] + 1})
        with self.assertRaisesRegex(ValueError, "申报主表与税源明细金额不一致"):
            merge_returns(history[0][1], conflicting)

    def test_ambiguous_rent_account_and_nonstatutory_rate_are_unresolved(self):
        history = [_rent_documents(month, goods=False) for month in range(1, 5)]
        ledgers = [item[0] for item in history]
        returns = [item[2] for item in history]
        duplicate = "6602.89"
        ambiguous = [replace(item, accounts=item.accounts | {
            duplicate: replace(item.accounts["6602.88"], code=duplicate, name="管理费用-仓库租金"),
        }) for item in ledgers]
        reduced = [
            replace(item, amounts=item.amounts | {"stamp_rent_due": item.amounts["stamp_rent_due"] / 2})
            for item in returns
        ]
        for inputs, filed, unresolved in (
            (ambiguous, returns, {"stamp_rent_base", "stamp_rent_due"}),
            (ledgers, reduced, {"stamp_rent_due"}),
        ):
            with self.subTest(unresolved=unresolved):
                rules, = compile_company_rules(inputs, filed, offline=True)
                self.assertEqual(set(rules.unresolved_fields), unresolved)
                current = replace(inputs[-1], period="2026M05")
                draft = execute(current, rules)
                self.assertIsNone(draft.tax_burden["印花税"])
                self.assertTrue(any(alert.code == "UNRESOLVED_LINE" for alert in draft.alerts))


class OfficialFormTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ledgers = []
        cls.returns = []
        cls.inputs = []
        for index in range(4):
            month = index + 1
            period = f"2026M{month:02d}"
            entries, raw_declarations = _quarter(index, period, {})
            amounts = {row["栏位编码"]: row["申报金额"] for rows in raw_declarations.values() for row in rows}
            accounts = _book({"余额表": [
                [_date_range(month)], ["科目编号", "科目全称", "借方发生额", "贷方发生额"],
                *[[row["科目编码"], row["科目名称"], row["本期借方发生额"], row["本期贷方发生额"]]
                  for row in entries],
            ]})
            cls.ledgers.append(parse_ledger("总账.xlsx", accounts))
            cls.returns.extend((parse_return("申报记录.xlsx", _vat_workbook(month, amounts)),
                                parse_return("税源记录.xlsx", _stamp_workbook(month, amounts))))
            cls.inputs.append(amounts)
        cls.rules = compile_rules(cls.ledgers, cls.returns, offline=True)

    def test_official_workbooks_train_and_populate_filing_line_references(self):
        self.assertEqual(len(self.rules.rules), 10)
        self.assertEqual(self.rules.periods, ["2026M01", "2026M02", "2026M03", "2026M04"])
        self.assertEqual(set(self.rules.source_layouts), {STAMP_SOURCE, VAT_GENERAL_LEGACY, VAT_SALES_LEGACY})
        self.assertEqual(self.returns[0].amounts["vat_due"], self.inputs[0]["vat_due"])
        self.assertEqual(self.returns[1].amounts["stamp_goods_due"], self.inputs[0]["stamp_goods_due"])
        draft = execute(replace(self.ledgers[-1], period="2026M05"), self.rules)
        workbook = load_workbook(BytesIO(draft_xlsx(draft, self.rules.source_layouts)), data_only=True)
        self.assertIn("增值税主表填报对照", workbook)
        self.assertEqual(workbook["增值税主表填报对照"]["D2"].value,
                         self.inputs[-1]["vat_goods_output"] + self.inputs[-1]["vat_service_output"])
        self.assertIsNone(workbook["增值税主表填报对照"]["D3"].value)
        self.assertEqual(workbook["印花税税源填报对照"]["D2"].value, self.inputs[-1]["stamp_goods_base"])
        workbook.close()

    def test_legacy_main_prefill_has_official_line_numbers_and_only_supported_amounts(self):
        draft = execute(replace(self.ledgers[-1], period="2026M05"), self.rules)
        exported = draft_xlsx(draft, self.rules.source_layouts)
        workbook = load_workbook(BytesIO(exported), data_only=True)
        try:
            sheet = workbook["旧版一般纳税人主表预填"]
            self.assertEqual(sheet["A1"].value, DRAFT_NOTICE)
            self.assertEqual(sheet["B3"].value, "2026-05-01 至 2026-05-31")
            rows = {row[1]: row[2:] for row in sheet.iter_rows(min_row=7, max_row=47, values_only=True)}
            self.assertEqual(set(rows), set(range(1, 42)))
            self.assertEqual({number: cells[0] for number, cells in rows.items() if cells[0] is not None}, {
                11: self.inputs[-1]["vat_goods_output"] + self.inputs[-1]["vat_service_output"],
                18: self.inputs[-1]["vat_input_tax"], 19: self.inputs[-1]["vat_due"], 24: self.inputs[-1]["vat_due"],
            })
            self.assertTrue(all(cells[1:] == (None, None, None) for cells in rows.values()))
            self.assertNotEqual(sheet["C17"].fill.fgColor, sheet["C18"].fill.fgColor)
        finally:
            workbook.close()
        with self.assertRaisesRegex(ValueError, "申报草稿"):
            parse_return("旧版主表2026M05.xlsx", exported)

    def test_missing_stamp_audit_source_suspends_stamp_prefill_only(self):
        previous = self.ledgers[-1]
        current = replace(previous, period="2026M05")
        missing = replace(current, accounts={code: account for code, account in current.accounts.items()
                                             if code != STAMP_EXPENSE_CODE})
        partial = replace(current, incomplete_accounts={STAMP_EXPENSE_CODE: ("2026M05",)})
        unused = replace(current, accounts={code: account for code, account in current.accounts.items()
                                            if code != "1002.01"})
        for account_book, reason in ((missing, "未出现在本期账表"), (partial, "缺少 2026M05"), (unused, None)):
            with self.subTest(reason=reason):
                draft = execute(account_book, self.rules)
                lines = {line.field: line for line in draft.lines}
                self.assertEqual(lines["stamp_goods_due"].amount, self.inputs[-1]["stamp_goods_due"])
                warnings = [alert for alert in draft.alerts if alert.code == "RULE_ACCOUNT_MISSING"]
                if reason is not None:
                    warning, = warnings
                    self.assertIn(STAMP_EXPENSE_CODE, warning.message)
                    self.assertIn(reason, warning.message)
                    self.assertIsNone(lines["stamp_booked"].amount)
                    self.assertIn("RULE\\_ACCOUNT\\_MISSING", render_workpaper(draft, self.rules))
                else:
                    self.assertFalse(warnings)
                workbook = load_workbook(BytesIO(draft_xlsx(draft, self.rules.source_layouts)), data_only=True)
                try:
                    basis = workbook["印花税税源填报对照"]["D2"].value
                    self.assertEqual(basis, None if reason else self.inputs[-1]["stamp_goods_base"])
                    self.assertEqual(workbook["旧版一般纳税人主表预填"]["C30"].value, self.inputs[-1]["vat_due"])
                finally:
                    workbook.close()

    def test_legacy_vat_sales_reference_waits_for_scope_review(self):
        previous = self.ledgers[-1]
        revenue = previous.accounts["6001.01"]
        changes = {
            "NEW_ACCOUNT": Account("6001.05", "主营业务收入-软件著作权转让", Decimal(0), Decimal("360000")),
            "ACCOUNT_RENAMED": replace(revenue, name="主营业务收入-业务口径变更"),
        }
        for alert_code, account in changes.items():
            with self.subTest(alert_code=alert_code):
                current = replace(previous, period="2026M05", accounts=previous.accounts | {account.code: account})
                draft = execute(current, self.rules)
                self.assertIn(alert_code, {alert.code for alert in draft.alerts})
                sales = next(line for line in draft.lines if line.field == "vat_goods_sales")
                self.assertEqual(sales.amount, self.inputs[-1]["vat_goods_sales"])
                workbook = load_workbook(BytesIO(draft_xlsx(draft, self.rules.source_layouts)), data_only=True)
                try:
                    appendix = workbook["增值税销售附表填报对照"]
                    for row in range(2, 6):
                        self.assertIsNone(appendix.cell(row, 4).value)
                        self.assertEqual(appendix.cell(row, 5).value, "人工填报")
                    self.assertIsNone(workbook["增值税主表填报对照"]["D2"].value)
                    prefill = workbook["旧版一般纳税人主表预填"]
                    self.assertTrue(all(row[0] is None for row in prefill.iter_rows(
                        min_row=7, max_row=47, min_col=3, max_col=3, values_only=True,
                    )))
                finally:
                    workbook.close()

    def test_preexisting_zero_revenue_account_becoming_active_requires_scope_review(self):
        dormant = Account("6051.89", "其他业务收入-许可使用费", Decimal(0), Decimal(0))
        history = [replace(ledger, accounts=ledger.accounts | {dormant.code: dormant}) for ledger in self.ledgers]
        rules = compile_rules(history, self.returns, offline=True)
        rules, = parse_rulebook(dump_rulebook((rules,)).encode())
        self.assertIn(dormant.code, rules.inactive_revenue_accounts)

        current = replace(history[-1], period="2026M05")
        regular = execute(current, rules)
        self.assertNotIn("REVENUE_ACCOUNT_ACTIVATED", {alert.code for alert in regular.alerts})
        for debit, credit in ((0, 1000), (1000, 1000), (1000, 0)):
            with self.subTest(debit=debit, credit=credit):
                changed = replace(dormant, debit=Decimal(debit), credit=Decimal(credit))
                draft = execute(replace(current, accounts=current.accounts | {dormant.code: changed}), rules)
                alerts = {alert.code: alert.message for alert in draft.alerts}
                self.assertIn(dormant.code, alerts["REVENUE_ACCOUNT_ACTIVATED"])
                self.assertTrue({"NEW_ACCOUNT", "VAT_OUTPUT_LEDGER_DIFF", "BURDEN_DRIFT"}.isdisjoint(alerts))
                workbook = load_workbook(BytesIO(draft_xlsx(draft, rules.source_layouts)), data_only=True)
                try:
                    self.assertIsNone(workbook["印花税税源填报对照"]["D2"].value)
                    self.assertIsNone(workbook["旧版一般纳税人主表预填"]["C30"].value)
                finally:
                    workbook.close()

        data = json.loads(dump_rulebook((rules,)))
        data.pop("inactive_revenue_accounts")
        legacy, = parse_rulebook(json.dumps(data).encode())
        self.assertEqual(legacy.inactive_revenue_accounts, [])
        data["inactive_revenue_accounts"] = ["1002.01"]
        with self.assertRaisesRegex(ValueError, "收入科目清单无效"):
            parse_rulebook(json.dumps(data).encode())
        partial = compile_rules([self.ledgers[0], *history[1:]], self.returns, offline=True)
        self.assertNotIn(dormant.code, partial.inactive_revenue_accounts)

    def test_independent_booked_output_detects_changed_sales_mix_without_new_accounts(self):
        output_code = "2221.01.01"
        learned = next(rule for rule in self.rules.rules if rule.field == "vat_booked_output")
        self.assertEqual(learned.formula, "a_2221_01_01_credit")
        correct = replace(self.ledgers[-1], period="2026M05")
        account = correct.accounts[output_code]
        cases = (
            (correct.accounts | {output_code: replace(account, credit=account.credit - Decimal(120))},
             "VAT_OUTPUT_LEDGER_DIFF"),
            (correct.accounts | {output_code: replace(account, debit=Decimal(12))}, "VAT_OUTPUT_UNVERIFIED"),
            ({code: account for code, account in correct.accounts.items() if code != output_code}, "VAT_OUTPUT_UNVERIFIED"),
        )
        for accounts, alert_code in cases:
            with self.subTest(alert=alert_code):
                current = replace(correct, accounts=accounts)
                draft = execute(current, self.rules)
                alerts = {alert.code: alert for alert in draft.alerts}
                self.assertIn(alert_code, alerts)
                self.assertNotIn("NEW_ACCOUNT", alerts)
                self.assertNotIn("BURDEN_DRIFT", alerts)
                if alert_code == "VAT_OUTPUT_LEDGER_DIFF":
                    self.assertIn("-120.00", alerts[alert_code].message)
                due = next(line.amount for line in draft.lines if line.field == "vat_due")
                self.assertEqual(due, self.inputs[-1]["vat_due"])
                workbook = load_workbook(BytesIO(draft_xlsx(draft, self.rules.source_layouts)), data_only=True)
                try:
                    self.assertIsNone(workbook["旧版一般纳税人主表预填"]["C30"].value)
                    self.assertEqual(workbook["印花税税源填报对照"]["D2"].value, self.inputs[-1]["stamp_goods_base"])
                finally:
                    workbook.close()

        old_rule = self.rules.model_copy(update={"rules": [rule for rule in self.rules.rules
                                                          if rule.field != "vat_booked_output"]})
        previous = execute(correct, old_rule)
        self.assertFalse(any(alert.code.startswith("VAT_OUTPUT_") for alert in previous.alerts))

        other_code = "2221.01.08"
        ambiguous = [replace(ledger, accounts=ledger.accounts | {
            other_code: replace(ledger.accounts[output_code], code=other_code, name="应交税费-其他销项税额"),
        }) for ledger in self.ledgers]
        unknown = compile_rules(ambiguous, self.returns, offline=True)
        self.assertNotIn("vat_booked_output", {rule.field for rule in unknown.rules})

    def test_duplicate_and_carryover_are_not_silently_assumed_zero(self):
        amounts = self.inputs[0]
        form = parse_return("增值税申报.xlsx", _vat_workbook(1, amounts, carryover=100))
        self.assertEqual(form.amounts["vat_main_row_13"], Decimal("100.00"))
        self.assertEqual(form.amounts["vat_main_input_adjustment"], Decimal("-100.00"))
        sources = parse_return("印花税税源.xlsx", _stamp_workbook(1, amounts, with_due=False))
        self.assertNotIn("stamp_goods_due", sources.amounts)
        month_conflict = _vat_workbook(1, amounts)
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_return("增值税2026M02.xlsx", month_conflict)

    def test_uncovered_scope_keeps_vat_main_totals_unfilled(self):
        unsupported = parse_return("增值税申报.xlsx", _vat_workbook(1, self.inputs[0], carryover=100))
        rules = compile_rules(self.ledgers, [unsupported, *self.returns[1:]], offline=True)
        draft = execute(replace(self.ledgers[-1], period="2026M05"), rules)
        workbook = load_workbook(BytesIO(draft_xlsx(draft, rules.source_layouts)), data_only=True)
        self.assertIsNone(workbook["增值税主表填报对照"]["D2"].value)
        self.assertIsNone(workbook["增值税主表填报对照"]["D6"].value)
        workbook.close()

    def test_combined_stamp_return_supplies_due_and_checks_source_totals(self):
        amounts = self.inputs[0]
        source = parse_return("税源明细.xlsx", _stamp_workbook(1, amounts, with_due=False))
        main = parse_return("财行税申报.xlsx", _stamp_main(1, amounts))
        merged = merge_returns(source, main)
        self.assertEqual(merged.amounts["stamp_goods_due"], amounts["stamp_goods_due"])
        self.assertEqual(merged.amounts["stamp_goods_remission"], 5)
        self.assertEqual(merged.amounts["stamp_goods_paid"], 3)
        self.assertEqual(merged.amounts["stamp_goods_payable"], amounts["stamp_goods_due"] - 8)
        self.assertEqual(merged.source_layouts, {STAMP_MAIN, STAMP_SOURCE})
        self.assertNotIn("stamp_main_other_items", merged.amounts)
        differing = parse_return("财行税申报.xlsx", _stamp_main(1, amounts, adjustment=1))
        with self.assertRaisesRegex(ValueError, "申报主表与税源明细金额不一致"):
            merge_returns(source, differing)
        with self.assertRaisesRegex(ValueError, "买卖合同应补（退）税额与应纳税额.*不一致"):
            parse_return("财行税申报.xlsx", _stamp_main(1, amounts, payment_delta=1))

    def test_stamp_as_filed_report_preserves_payment_and_refund_amounts(self):
        ledger = replace(self.ledgers[-1], period="2026M05")
        stamp_returns = self.returns[1::2]
        rules, = compile_company_rules(self.ledgers, stamp_returns, offline=True)
        filing, = execute_company([ledger], (rules,)).drafts
        actual = parse_return("财行税申报.xlsx", _stamp_main(5, self.inputs[-1]))
        report = compare_filed(filing.draft, [actual])
        lines = {row.field: row for row in report.rows}
        for key, expected, label in (("remission", 5, "减免税额"), ("paid", 3, "已缴税额"),
                                     ("payable", self.inputs[-1]["stamp_goods_due"] - 8, "应补（退）税额")):
            row = lines[f"stamp_goods_{key}"]
            self.assertEqual((row.label, row.draft, row.filed, row.status),
                             (f"买卖合同 · {label}", None, expected, "草稿待补"))
        self.assertFalse(report.passed)

    def test_stamp_settlements_are_separate_by_topic_and_partial_totals_are_flagged(self):
        raw = _book({STAMP_MAIN_TITLE: [
            [_date_range(5)],
            ["税种", "税目", "计税依据", "应纳税额", "减免税额", "已缴税额", "应补（退）税额"],
            ["印花税", "买卖合同", 100000, 30, 2, 6, 22],
            ["印花税", "买卖合同", 100000, 30, 3, None, 27],
            ["印花税", "租赁合同", 100000, 100, 0, 103, -3],
        ]})
        values = parse_return("财行税申报.xlsx", raw).amounts
        self.assertEqual(values["stamp_goods_remission"], 5)
        self.assertEqual(values["stamp_goods_payable"], 49)
        self.assertNotIn("stamp_goods_paid", values)
        self.assertEqual(values["stamp_main_settlement_partial"], 1)
        self.assertEqual((values["stamp_rent_remission"], values["stamp_rent_paid"], values["stamp_rent_payable"]),
                         (0, 103, -3))

    def test_learns_stamp_settlement_only_from_exact_topic_specific_accounts(self):
        reliefs = (7, 18, 12, 23)
        payments = (15, 30, 26, 39)
        relief_code, paid_code = "2221.90.01", "2221.90.02"

        def with_accounts(ledger, relief, paid, *, reversal=0):
            entries = (
                Account(relief_code, "应交税费-印花税-买卖合同-本期减免", Decimal(relief), Decimal(0)),
                Account(paid_code, "应交税费-印花税-买卖合同-本期已缴", Decimal(paid), Decimal(reversal)),
            )
            return replace(ledger, accounts=ledger.accounts | {entry.code: entry for entry in entries})

        def filed(month, source, relief, paid):
            due = source["stamp_goods_due"]
            data = _book({STAMP_MAIN_TITLE: [
                [_date_range(month)],
                ["税种", "税目", "计税依据", "应纳税额", "减免税额", "已缴税额", "应补（退）税额"],
                ["印花税", "买卖合同", source["stamp_goods_base"], due, relief, paid, due - relief - paid],
            ]})
            return parse_return("印花税申报.xlsx", data)

        ledgers = [with_accounts(ledger, relief, paid)
                   for ledger, relief, paid in zip(self.ledgers, reliefs, payments)]
        returns = [filed(month, values, relief, paid)
                   for month, (values, relief, paid) in enumerate(zip(self.inputs, reliefs, payments), 1)]
        rules = compile_company_rules(ledgers, returns, offline=True)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "rules.json"
            save_rulebook(path, rules)
            persisted = path.read_bytes()
            rules = parse_rulebook(persisted)
            older_scope = compile_company_rules(self.ledgers, self.returns[1::2], offline=True)
            with self.assertRaisesRegex(ValueError, "结算栏位覆盖有所退化"):
                save_rulebook(path, older_scope)
            self.assertEqual(path.read_bytes(), persisted)
        payable = next(rule for rule in rules[0].rules if rule.field == "stamp_goods_payable")
        self.assertEqual(payable.formula, "f_stamp_goods_due - f_stamp_goods_remission - f_stamp_goods_paid")
        ambiguous_code = "2221.90.03"
        ambiguous = [replace(ledger, accounts=ledger.accounts | {
            ambiguous_code: replace(ledger.accounts[paid_code], code=ambiguous_code),
        }) for ledger in ledgers]
        inconclusive, = compile_company_rules(ambiguous, returns, offline=True)
        self.assertIn("stamp_goods_paid", inconclusive.unresolved_fields)
        self.assertIn("stamp_goods_payable", inconclusive.unresolved_fields)
        current = replace(self.ledgers[-1], period="2026M05")
        due = self.inputs[-1]["stamp_goods_due"]
        for relief, paid, reverse, expected in ((13, 27, 0, due - 40), (0, 0, 0, due),
                                                (13, 27, 1, None), (13, due, 0, None)):
            with self.subTest(relief=relief, paid=paid, reversal=reverse):
                item, = execute_company([with_accounts(current, relief, paid, reversal=reverse)], rules).drafts
                lines = {line.field: line.amount for line in item.draft.lines}
                self.assertEqual(lines["stamp_goods_payable"], expected)
                book = load_workbook(BytesIO(draft_xlsx(item.draft, item.rules.source_layouts)), data_only=True)
                try:
                    sheet = book["印花税主表预填"]
                    self.assertEqual([sheet[f"{col}4"].value for col in "IJK"],
                                     [relief, paid, float(expected)] if expected is not None else [None] * 3)
                finally:
                    book.close()
                if expected is not None:
                    self.assertTrue(compare_filed(item.draft, [filed(5, self.inputs[-1], relief, paid)]).reconciled)
    def test_change_of_frequency_and_legacy_form_version(self):
        with self.assertRaisesRegex(ValueError, "相同的月度或季度"):
            execute(replace(self.ledgers[-1], period="2026Q3"), self.rules)
        draft = execute(replace(self.ledgers[-1], period="2027M01"), self.rules)
        self.assertTrue(any(alert.code == "VAT_FORM_VERSION" for alert in draft.alerts))
        workbook = load_workbook(BytesIO(draft_xlsx(draft, self.rules.source_layouts)), data_only=True)
        self.assertNotIn("增值税主表填报对照", workbook.sheetnames)
        self.assertNotIn("旧版一般纳税人主表预填", workbook.sheetnames)
        next_form = workbook["新版增值税主表填报对照"]
        amounts = {label.split()[0]: value for _, _, label, value, _ in next_form.iter_rows(min_row=2, values_only=True)}
        expected = self.inputs[-1]
        self.assertEqual(amounts["0A00"], expected["vat_goods_sales"] + expected["vat_service_sales"])
        self.assertEqual(amounts["0B01"], expected["vat_goods_output"] + expected["vat_service_output"])
        self.assertEqual(amounts["0B06"], expected["vat_input_tax"])
        self.assertIsNone(amounts["0B20"])
        self.assertIn("印花税税源填报对照", workbook.sheetnames)
        workbook.close()

    def test_month_and_quarter_ranges(self):
        self.assertEqual(period_labels("2024年2月1日至2024年2月29日"), {"2024M02"})
        self.assertEqual(period_labels("2026-04-01 至 2026-06-30"), {"2026Q2"})
        with self.assertRaisesRegex(ValueError, "完整"):
            period_labels("2026-04-02 至 2026-04-30")
