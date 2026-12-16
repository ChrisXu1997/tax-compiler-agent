from calendar import monthrange
from dataclasses import replace
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from core.data_io import LEDGER_COLUMNS, parse_ledger, parse_ledgers
from core.filing_workflow import compile_company_rules, execute_company
from core.schema import LEDGER_SOURCE, PROFIT_SOURCE, STAMP, VAT, Account, Ledger, Return
from core.tax_executor import render_workpaper
from core.workspace import dump_rulebook, parse_rulebook, workspace_key
from test_small_vat import tax_excel, tax_form, workbook

APP = Path(__file__).resolve().parents[1] / "dev_console.py"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
QUARTERS = ("2025Q1", "2025Q2", "2025Q3", "2025Q4")
AMOUNTS = (400000, 510000, 570000, 690000)


def profit_excel(period, amount, *, cumulative=False, unit="元", title="财务报表·利润表"):
    if cumulative:
        headings = ["项目", "行次", "本期金额", "上期金额"]
        values = ["一、营业收入", 1, amount, 999999]
    else:
        headings = ["项目", "行次", "本年累计金额", "本期金额"]
        values = ["一、营业收入", 1, 999999, amount]
    return workbook("利润表", [[title], ["报告期", period], [f"金额单位：{unit}"], headings, values])


def profit(period, amount, **options):
    return parse_ledger("企业利润表.xlsx", profit_excel(period, amount, **options))


def stamp_return(period, revenue):
    base = Decimal(revenue) * Decimal("0.8")
    return Return(period, {"stamp_goods_base": base, "stamp_goods_due": base * Decimal("0.0003")})


class ProfitWorkflowTests(unittest.TestCase):
    def test_mixed_company_profit_workbooks_compile_and_execute_using_entity_revenue(self):
        def parsed(period, revenue):
            book = load_workbook(BytesIO(profit_excel(period, revenue, title="母公司利润表")))
            consolidated = book.copy_worksheet(book.active)
            consolidated.title = "集团资料"
            consolidated["A1"] = "利润表（合并）"
            consolidated["D5"] = revenue * 3
            output = BytesIO()
            book.save(output)
            book.close()
            notices = []
            [ledger] = parse_ledgers("企业财务资料.xlsx", output.getvalue(), notice=notices.append)
            self.assertIn("工作表“集团资料” · 合并利润表", notices[0])
            return ledger

        history = [parsed(period, amount) for period, amount in zip(QUARTERS, AMOUNTS)]
        filed = [stamp_return(period, amount) for period, amount in zip(QUARTERS, AMOUNTS)]
        rules = compile_company_rules(history, filed, offline=True)
        draft = execute_company([parsed("2026Q1", 620000)], rules).drafts[0].draft
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "stamp_goods_due"), Decimal("148.80"))

    def test_consolidated_profit_only_is_withheld_instead_of_treated_as_entity_revenue(self):
        for title in ("《合并利润表》", "集团合并损益表", "利润表（合并口径）"):
            with self.subTest(title=title), self.assertRaisesRegex(ValueError, "科目余额表或利润表（单体）"):
                parse_ledger("财务报表.xlsx", profit_excel("2026Q1", 600000, title=title))
        csv = "利润表\n编制单位,科技集团有限公司\n报表口径,合并\n报告期,2026Q1\n项目,本季金额\n营业收入,600000\n"
        with self.assertRaisesRegex(ValueError, "只有辅助财务报表"):
            parse_ledgers("财务资料.csv", csv.encode())
        [standalone] = parse_ledgers("财务资料.csv", csv.replace("口径,合并", "口径,单体").encode())
        self.assertEqual(standalone.revenue(), Decimal(600000))

    def test_small_enterprise_profit_prefers_current_and_records_missing_vat_inputs(self):
        ledgers = [profit(period, amount) for period, amount in zip(QUARTERS, AMOUNTS)]
        stamp = [stamp_return(period, revenue) for period, revenue in zip(QUARTERS, AMOUNTS)]
        self.assertEqual(ledgers[0].revenue(), AMOUNTS[0])
        self.assertEqual(ledgers[0].source_kind, PROFIT_SOURCE)
        rules = compile_company_rules(ledgers, stamp, offline=True)
        rules = parse_rulebook(dump_rulebook(rules).encode("utf-8"))
        self.assertEqual(rules[0].ledger_source, PROFIT_SOURCE)
        self.assertIn("stamp_booked", rules[0].unresolved_fields)
        draft = execute_company([profit("2026Q1", 620000)], rules).drafts[0].draft
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "stamp_goods_due"), Decimal("148.80"))
        self.assertTrue(any(alert.code == "PROFIT_SCOPE" for alert in draft.alerts))
        self.assertIn("利润表营业收入", render_workpaper(draft, rules[0]))
        self.assertEqual(list(draft.tax_burden), [STAMP])

    def test_cumulative_history_normalizes_and_initial_forecast_reuses_prior_from_rules(self):
        periods = ("2026M01", "2026M02", "2026M03", "2026M04")
        monthly = (120000, 140000, 165000, 190000)
        totals = [sum(monthly[:index]) for index in range(1, len(monthly) + 1)]
        ledgers = [profit(period, total, cumulative=True) for period, total in zip(periods, totals)]
        returns = [tax_form(period, amount) for period, amount in zip(periods, monthly)]
        rules = compile_company_rules(ledgers, returns, offline=True)
        self.assertEqual(rules[0].profit_snapshots["2026M04"], 615000)
        new = profit("2026M05", 823000, cumulative=True)
        result = execute_company([new], rules)
        self.assertFalse(result.notices)
        draft = result.drafts[0].draft
        self.assertEqual(draft.revenue, 208000)
        self.assertEqual(draft.ledger_periods, ("2026M04", "2026M05"))
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), 2080)
        pending = execute_company([profit("2026M06", 1033000, cumulative=True)], rules)
        self.assertFalse(pending.drafts)
        self.assertIn("2026M05", pending.notices[0])
        with self.assertRaisesRegex(ValueError, "2026M01"):
            compile_company_rules(ledgers[1:], returns, offline=True)

    def test_recent_training_window_uses_earlier_cumulative_statement_for_differencing(self):
        history, declarations = [], []
        for year, months in ((2025, 12), (2026, 2)):
            total = 0
            for month in range(1, months + 1):
                period = f"{year}M{month:02d}"
                revenue = 100000 + month * 10000
                total += revenue
                history.append(profit(period, total, cumulative=True))
                declarations.append(stamp_return(period, revenue))
        rules = compile_company_rules(history, declarations, offline=True)
        expected = [item.period for item in history[2:]]
        self.assertEqual(rules[0].periods, expected)
        goods_base = next(rule for rule in rules[0].rules if rule.field == "stamp_goods_base")
        self.assertEqual([item.period for item in goods_base.backtest], expected)
        self.assertEqual(goods_base.backtest[0].calculated, Decimal(104000))

        draft, = execute_company([profit("2026M03", total + 130000, cumulative=True)], rules).drafts
        self.assertEqual(draft.draft.revenue, Decimal(130000))
        self.assertEqual(next(line.amount for line in draft.draft.lines if line.field == "stamp_goods_due"),
                         Decimal("31.20"))

    def test_mixing_financial_sources_cannot_inflate_a_quarter_or_reuse_rules(self):
        ledgers = [profit(period, amount) for period, amount in zip(QUARTERS, AMOUNTS)]
        stamp = [stamp_return(period, revenue) for period, revenue in zip(QUARTERS, AMOUNTS)]
        rules = compile_company_rules(ledgers, stamp, offline=True)
        account = Account("6001", "主营业务收入", Decimal(0), Decimal(620000))
        wrong = execute_company([Ledger("2026Q1", {account.code: account})], rules)
        self.assertFalse(wrong.drafts)
        self.assertIn("资料类型", wrong.notices[0])
        mix = [profit("2026M01", 200000), Ledger("2026M02", {account.code: account}), profit("2026M03", 210000)]
        self.assertFalse(execute_company(mix, rules).drafts)
        changed = [*ledgers[:-1], Ledger(ledgers[-1].period, {account.code: account})]
        with self.assertRaisesRegex(ValueError, "统一使用"):
            compile_company_rules(changed, stamp, offline=True)

    def test_invalid_units_and_period_do_not_silently_convert(self):
        with self.assertRaisesRegex(ValueError, "金额单位不一致或无法识别"):
            profit("2026Q1", 62, unit="美元")
        with self.assertRaisesRegex(ValueError, "人民币口径"):
            profit("2026Q1", 62, unit="万元 币别：USD")
        with self.assertRaisesRegex(ValueError, "金额单位不一致"):
            profit("2026Q1", 62, unit="万元 金额单位：千元")
        with self.assertRaisesRegex(ValueError, "最多保留两位小数"):
            profit("2026Q1", "62.0000001", unit="万元")
        self.assertEqual(profit("2026Q1", "62.000001", unit="人民币万元").revenue(), Decimal("620000.01"))
        csv = "利润表\n金额单位（千元）\n报告期,2026Q1\n项目,本季度金额\n营业收入,620.00001\n"
        self.assertEqual(parse_ledger("利润表.csv", csv.encode()).revenue(), Decimal("620000.01"))
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledger("利润表2026Q2.xlsx", profit_excel("2026Q1", 620000))
        rows = [["利润表"], ["项目", "本期金额"], ["经营收入", 1000000]]
        with self.assertRaisesRegex(ValueError, "发生额"):
            parse_ledger("利润表2026Q1.xlsx", workbook("利润表", rows))

    def test_compiler_chooses_one_complete_source_and_keeps_existing_source_on_update(self):
        profit_ledgers = [profit(period, amount) for period, amount in zip(QUARTERS, AMOUNTS)]
        balances = []
        for period, amount in zip(QUARTERS, AMOUNTS):
            entry = Account("6001", "主营业务收入", Decimal(0), Decimal(amount))
            balances.append(Ledger(period, {entry.code: entry}))
        declarations = [stamp_return(period, amount) for period, amount in zip(QUARTERS, AMOUNTS)]

        complete = compile_company_rules([*profit_ledgers, *balances], declarations, offline=True)
        self.assertEqual(complete[0].ledger_source, LEDGER_SOURCE)
        fallback = compile_company_rules([*profit_ledgers, *balances[:-1]], declarations, offline=True)
        self.assertEqual(fallback[0].ledger_source, PROFIT_SOURCE)
        update = compile_company_rules([*balances, *profit_ledgers], declarations, offline=True, previous=fallback)
        self.assertEqual(update[0].ledger_source, PROFIT_SOURCE)
        current, = execute_company([profit("2026Q1", 620000)], update).drafts
        self.assertEqual(next(line.amount for line in current.draft.lines if line.field == "stamp_goods_due"),
                         Decimal("148.80"))

        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            compile_company_rules([replace(ledger, taxpayer="a" * 64) for ledger in balances]
                                  + [replace(ledger, taxpayer="b" * 64) for ledger in profit_ledgers],
                                  declarations, offline=True)

    def test_current_period_uses_same_period_ledger_and_cumulative_profit_for_different_taxes(self):
        stamp_history = []
        for period, amount in zip(QUARTERS, AMOUNTS):
            entry = Account("6001", "主营业务收入", Decimal(0), Decimal(amount))
            stamp_history.append(Ledger(period, {entry.code: entry}))
        stamp_rules = compile_company_rules(stamp_history, [stamp_return(item.period, item.revenue())
                                                          for item in stamp_history], offline=True)
        vat_periods = ("2025Q2", "2025Q3", "2025Q4", "2026Q1")
        vat_sales = (410000, 540000, 485000, 690000)
        vat_rules = compile_company_rules(
            [profit(period, amount, cumulative=period == "2026Q1") for period, amount in zip(vat_periods, vat_sales)],
            [tax_form(period, amount) for period, amount in zip(vat_periods, vat_sales)], offline=True,
        )
        rules = (*stamp_rules, *vat_rules)
        period = "2026Q2"
        sale = Account("6001", "主营业务收入", Decimal(0), Decimal(530000))
        balance = Ledger(period, {sale.code: sale})
        profit_statement = profit(period, 1120000, cumulative=True)
        result = execute_company([profit_statement, balance], rules)
        self.assertFalse(result.notices)
        drafts = {next(iter(item.draft.tax_burden)): item.draft for item in result.drafts}
        self.assertEqual(drafts[STAMP].revenue, Decimal(530000))
        self.assertEqual(drafts[VAT].revenue, Decimal(430000))
        self.assertEqual(drafts[VAT].ledger_periods, ("2026Q1", period))
        self.assertEqual(next(line.amount for line in drafts[VAT].lines if line.field == "vat_due"), Decimal(4300))

        incomplete = execute_company([balance], rules, supporting_profit=(profit_statement,))
        self.assertEqual([tuple(item.draft.tax_burden) for item in incomplete.drafts], [(STAMP,)])
        self.assertIn("请上传利润表", incomplete.notices[0])
        self.assertIn(period, incomplete.notices[0])

        later_balance = replace(balance, period="2026Q3")
        later_profit = profit("2026Q4", 575000)
        partial = execute_company([balance, profit_statement, later_balance, later_profit], rules)
        self.assertEqual({(item.draft.period, next(iter(item.draft.tax_burden))) for item in partial.drafts},
                         {("2026Q2", VAT), ("2026Q2", STAMP), ("2026Q3", STAMP), ("2026Q4", VAT)})
        self.assertEqual(set(partial.notices), {
            "增值税 · 2026Q3 未生成草稿，请上传该所属期的利润表。",
            "印花税 · 2026Q4 未生成草稿，请上传该所属期的科目余额表。",
        })

        october_balance = replace(balance, period="2026M10")
        this_quarter = execute_company([balance, profit_statement, october_balance], rules)
        self.assertEqual(len(this_quarter.drafts), 2)
        self.assertFalse(this_quarter.notices)
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            execute_company([replace(balance, taxpayer="a" * 64), replace(profit_statement, taxpayer="b" * 64)],
                            stamp_rules)

    def test_explicit_month_column_and_year_to_date_range_pair_history_and_draft(self):
        monthly = (120000, 140000, 165000, 190000, 208000)
        ledgers = []
        for month, amount in enumerate(monthly, start=1):
            end = monthrange(2026, month)[1]
            rows = [["利润表"], [f"2026年1月1日至2026年{month}月{end}日"],
                    ["项目", "本月金额", "本年累计金额"], ["营业收入", amount, sum(monthly[:month])]]
            ledgers.append(parse_ledger("企业利润表.xlsx", workbook("利润表", rows)))
        self.assertEqual([ledger.period for ledger in ledgers], [f"2026M{month:02d}" for month in range(1, 6)])
        returns = [tax_form(ledger.period, amount) for ledger, amount in zip(ledgers[:-1], monthly)]
        rules = compile_company_rules(ledgers[:-1], returns, offline=True)
        rules = parse_rulebook(dump_rulebook(rules).encode("utf-8"))
        filing, = execute_company(ledgers[-1:], rules).drafts
        self.assertEqual(filing.draft.revenue, Decimal(208000))
        self.assertEqual(next(line.amount for line in filing.draft.lines if line.field == "vat_due"), Decimal(2080))

    def test_quarter_inference_requires_explicit_frequency_and_consistent_date(self):
        def parsed(date_range, heading, filename="企业利润表.xlsx"):
            rows = [["利润表"], [date_range], ["项目", heading], ["营业收入", 620000]]
            return parse_ledger(filename, workbook("利润表", rows))

        self.assertEqual(parsed("2026年1月至6月", "本季金额").period, "2026Q2")
        with self.assertRaisesRegex(ValueError, "未到季度末"):
            parsed("2026年1月至5月", "本季金额")
        with self.assertRaisesRegex(ValueError, "月度或季度口径不一致"):
            parsed("2026年1月至6月", "本季金额", "企业利润表2026M06.xlsx")
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parsed("2026年1月至6月", "本年累计金额")

    def test_profit_header_accepts_a_compact_month_without_a_dated_filename(self):
        content = "利润表\n报告期,202610\n项目,本月金额\n营业收入,120000\n"
        self.assertEqual(parse_ledger("利润表.csv", content.encode()).period, "2026M10")

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_next_month_uses_cumulative_profit_in_shared_workbook(self):
        with TemporaryDirectory() as temporary, patch("core.workspace.WORKSPACE_ROOT", Path(temporary) / "workspaces"), patch(
            "core.rule_compiler.model_configured", return_value=False
        ):
            key = workspace_key("默认企业")
            periods = ("2026M01", "2026M02", "2026M03", "2026M04")
            monthly = (120000, 140000, 165000, 190000)
            view = AppTest.from_file(str(APP)).run()
            view.file_uploader(key=f"history_ledgers_{key}").set_value([
                (f"{period}-利润表.xlsx", profit_excel(period, sum(monthly[:index + 1]) / 1000,
                                                    cumulative=True, unit="人民币千元"), MIME)
                for index, period in enumerate(periods)
            ])
            view.file_uploader(key=f"history_returns_{key}").set_value([
                (f"{period}-税表.xlsx", tax_excel(period, amount), MIME)
                for period, amount in zip(periods, monthly)
            ])
            view.button[1].click().run()
            self.assertFalse(view.error)
            for period, total, expected in (("2026M05", 823000, "2,080.00"), ("2026M06", 1033000, "2,100.00")):
                view = AppTest.from_file(str(APP)).run()
                document = load_workbook(BytesIO(profit_excel(period, str(Decimal(total) / 10000),
                                                              cumulative=True, unit="万元")))
                balance = document.create_sheet("科目余额表", 0)
                balance.append(LEDGER_COLUMNS)
                balance.append([period, "6001", "主营业务收入", 0, 800000])
                buffer = BytesIO()
                document.save(buffer)
                document.close()
                view.file_uploader(key=f"current_ledger_{key}").set_value([
                    (f"{period}-财务报表.xlsx", buffer.getvalue(), MIME)
                ]).run()
                self.assertFalse(view.exception)
                table = view.dataframe[0].value.set_index("栏位")
                self.assertEqual(table.loc["小规模应纳税额合计", "金额（元）"], expected)
