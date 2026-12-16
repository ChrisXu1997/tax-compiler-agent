import csv
from io import BytesIO, StringIO
import json
from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from core.data_io import (
    LEDGER_COLUMNS, RETURN_COLUMNS, parse_history_bundle, parse_ledger, parse_ledgers, parse_return, parse_returns,
)
from core.draft_export import draft_xlsx
from core.excel_import import read_ledger_grid
from core.rule_compiler import compile_rules
from core.tax_executor import execute
from core.taxpayer import taxpayer_fingerprint
from core.workspace import load_workspace_rules, save_workspace_rules, workspace_key
from mock_data_generator import HOLDOUT_PERIOD, PERIODS, _quarter


def _xlsx(title, rows):
    workbook = Workbook()
    workbook.active.title = title
    for row in rows:
        workbook.active.append(row)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _csv(rows, encoding="utf-8-sig", *, delimiter=","):
    stream = StringIO(newline="")
    csv.writer(stream, delimiter=delimiter).writerows(rows)
    return stream.getvalue().encode(encoding)


def _with_formula_caches(data: bytes, values: dict[str, str]) -> bytes:
    output = BytesIO()
    sheet = "xl/worksheets/sheet1.xml"
    namespace = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(BytesIO(data)) as source, ZipFile(output, "w") as target:
        for entry in source.infolist():
            content = source.read(entry)
            if entry.filename == sheet:
                root = ElementTree.fromstring(content)
                for coordinate, value in values.items():
                    root.find(f".//s:c[@r='{coordinate}']/s:v", namespace).text = value
                content = ElementTree.tostring(root)
            target.writestr(entry, content)
    return output.getvalue()


def _native_ledger(period, ledger):
    return _xlsx("科目余额", [
        ["科目余额查询"],
        ["报告期", period],
        ["科目全称", "科目编号", "期末余额", "贷方发生额", "借方发生额"],
        *[[row["科目名称"], row["科目编码"].replace(".", ""), row["期末余额（借正贷负）"],
           f'{row["本期贷方发生额"]:,.2f}' if row["本期贷方发生额"] else None,
           row["本期借方发生额"] or (0 if not row["本期贷方发生额"] else None)] for row in ledger],
        ["合计"],
    ])


class ImportWorkflowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ledgers, cls.declarations = [], []
        cls.period_balances = {}
        for index, period in enumerate(PERIODS):
            raw_ledger, raw_returns = _quarter(index, period, cls.period_balances)
            ledger = parse_ledger("企业科目余额.xlsx", _native_ledger(period, raw_ledger))
            cls.ledgers.append(ledger)
            if period == HOLDOUT_PERIOD:
                continue
            for title, rows in raw_returns.items():
                bare = _xlsx(title, [
                    ["项目名称", "本期数"],
                    *[[row["栏位名称"], row["申报金额"]] for row in rows],
                ])
                cls.declarations.append(parse_return(f"{title}_{period}.xlsx", bare))
        cls.rules = compile_rules(cls.ledgers[:-1], cls.declarations, offline=True)

    def test_direct_excel_import_and_excel_draft(self):
        self.assertEqual(len(self.rules.rules), 10)
        self.assertIn("600105", self.ledgers[-1].accounts)
        result = execute(self.ledgers[-1], self.rules)
        self.assertTrue(any("600105" in alert.message for alert in result.alerts))
        exported = load_workbook(BytesIO(draft_xlsx(result)), data_only=True)
        self.assertEqual(exported.sheetnames, ["复核状态", "印花税草稿", "增值税草稿"])
        vat = list(exported["增值税草稿"].values)
        dues = [row[3] for row in vat if row[1] == "vat_due"]
        self.assertEqual(dues, [130176])
        self.assertIn("待人工复核", exported["复核状态"]["B3"].value)
        exported.close()

    def test_reject_conflicting_quarters_and_ambiguous_amount_columns(self):
        raw_ledger, _ = _quarter(0, PERIODS[0], {})
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledger("总账2025Q2.xlsx", _native_ledger(PERIODS[0], raw_ledger))
        raw = _xlsx("增值税", [
            ["申报项目", "本期数", "本期金额"],
            ["增值税应纳税额", 100, 200],
        ])
        with self.assertRaisesRegex(ValueError, "多个.*候选列"):
            parse_return("回执2025Q1.xlsx", raw)

    def test_explicit_full_quarter_in_header(self):
        data = _xlsx("印花税", [
            ["税款所属期：2025年1月1日至2025年3月31日"],
            ["申报项目", "本期数"], ["买卖合同应纳税额", 7.2],
        ])
        form = parse_return("税收申报.xlsx", data)
        self.assertEqual(form.period, "2025Q1")
        self.assertEqual(form.amounts["stamp_goods_due"], Decimal("7.20"))

    def test_native_numeric_accounting_year_and_period_columns_support_distinct_months(self):
        headings = ["会计年度", "会计期间", "科目编码", "科目名称", "本期发生借方", "本期发生贷方"]
        rows = [headings, [2026, "第03期", "6001", "营业收入", 0, 100],
                ["2026年", 4, "6001", "营业收入", 0, 200]]
        result = parse_ledgers("余额表.xlsx", _xlsx("余额表", rows))
        self.assertEqual([(item.period, item.revenue()) for item in result], [("2026M03", 100), ("2026M04", 200)])
        filed = parse_return("申报明细.csv", _csv([
            ["会计年度", "会计期间", "税种", "栏位编码", "栏位名称", "申报金额"],
            [2026, 3, "增值税", "vat_due", "应纳增值税", 4],
        ]))
        self.assertEqual(filed.period, "2026M03")
        for row, message in (
            ([2026, 13, *rows[1][2:]], "期间月份必须"),
            ([2025, "2026-03", *rows[1][2:]], "会计年度与所属期冲突"),
            ([None, 3, *rows[1][2:]], "可识别的月份"),
        ):
            with self.subTest(row=row), self.assertRaisesRegex(ValueError, message):
                parse_ledger("余额表.xlsx", _xlsx("余额表", [headings, row]))

    def test_month_ranges_in_headers_accept_only_natural_months_and_quarters(self):
        for period, text in (
            ("2025Q1", "2025-01 至 2025-03"), ("2025Q1", "2025年1期至第3期"),
            ("2025Q1", "2025-01-2025-03"), ("2025M03", "2025-03 至 2025-03"),
            ("2025M03", "2025年 第3期"), ("2025M03", "2025-03"),
            ("2025Q3", "2025年 7 月至 9 月"), ("2025M03", "2025 M03"),
        ):
            with self.subTest(text=text):
                data = _xlsx("余额表", [["会计期间", text], LEDGER_COLUMNS[1:],
                                      ["6001", "营业收入", 0, 100]])
                self.assertEqual(parse_ledger("余额表.xlsx", data).period, period)
        for text in ("2025-01至2025-02", "2025-02至2025-04", "2025-12至2026-01", "2025-03至2025-01"):
            with self.subTest(text=text), self.assertRaisesRegex(ValueError, "完整自然月或自然季度"):
                parse_ledger("余额表.xlsx", _xlsx("余额表", [["会计期间", text], LEDGER_COLUMNS[1:],
                                                             ["6001", "营业收入", 0, 100]]))
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledger("余额表2025-04.xlsx", _xlsx("余额表", [["会计期间", "2025-03"], LEDGER_COLUMNS[1:],
                                                               ["6001", "营业收入", 0, 100]]))

    def test_explicit_month_notation_pairs_native_and_json_financials_and_returns(self):
        ledger_rows = [LEDGER_COLUMNS]
        return_rows = []
        for month, label in enumerate((202601, "2026/02", "2026.03", "２０２６０４"), start=1):
            sales = 90000 + month * 10000
            ledger_rows.append([label, "6001", "货物收入", 0, sales])
            tax_base = Decimal(sales) * Decimal("0.8")
            return_rows.extend([
                dict(zip(RETURN_COLUMNS, (f"2026/{month:02}", "印花税", "stamp_goods_base", "计税依据", tax_base))),
                dict(zip(RETURN_COLUMNS, (f"2026M{month:02}", "印花税", "stamp_goods_due", "应纳税额",
                                          tax_base * Decimal("0.0003")))),
            ])
        ledgers = parse_ledgers("历史余额表.xlsx", _xlsx("余额表", ledger_rows))
        returns = parse_returns("历史申报表.json", json.dumps(return_rows, ensure_ascii=False, default=str).encode())
        rules = compile_rules(ledgers, returns, offline=True, taxes=frozenset({"印花税"}))
        current = parse_ledger("本期余额表.csv", _csv([[
            "报表期间：2026.05",
        ], LEDGER_COLUMNS[1:], ["6001", "货物收入", 0, 140000]]))
        self.assertEqual(current.period, "2026M05")
        self.assertEqual(next(line.amount for line in execute(current, rules).lines if line.field == "stamp_goods_due"),
                         Decimal("33.60"))

    def test_short_month_requires_explicit_context_and_rejects_invalid_or_conflicting_values(self):
        detail = ["6001", "营业收入", 0, 100]
        self.assertEqual(parse_ledger("总账.xlsx", _xlsx("余额表", [["会计期间", 202610], LEDGER_COLUMNS[1:], detail])).period,
                         "2026M10")
        for title, header, message in (
            ("总账.xlsx", ["会计期间", "2026/13"], "月份必须"),
            ("总账2026M02.xlsx", ["会计期间", "202601"], "期间缺失或冲突"),
            ("总账202601.xlsx", ["凭证号", 202601], "期间缺失或冲突"),
            ("总账.xlsx", ["会计期间", 2026.1], "期间缺失或冲突"),
        ):
            with self.subTest(header=header), self.assertRaisesRegex(ValueError, message):
                parse_ledger(title, _xlsx("余额表", [header, LEDGER_COLUMNS[1:], detail]))

    def test_csv_history_and_current_ledger_generate_draft(self):
        history, filed = [LEDGER_COLUMNS], [RETURN_COLUMNS]
        balances = {}
        for index, period in enumerate(PERIODS):
            raw_ledger, raw_returns = _quarter(index, period, balances)
            ledger = [[record[column] for column in LEDGER_COLUMNS] for record in raw_ledger]
            if period == HOLDOUT_PERIOD:
                current = _csv([LEDGER_COLUMNS, *ledger], "gb18030")
                continue
            history.extend(ledger)
            filed.extend([record[column] for column in RETURN_COLUMNS]
                         for records in raw_returns.values() for record in records)
        rules = compile_rules(parse_ledgers("历史账表.csv", _csv(history)),
                              parse_returns("历史申报.csv", _csv(filed, "gb18030")), offline=True)
        draft = execute(parse_ledger(f"账表_{HOLDOUT_PERIOD}.csv", current), rules)
        amounts = {line.field: line.amount for line in draft.lines}
        self.assertEqual(amounts["vat_due"], Decimal("130176.00"))
        self.assertEqual(amounts["stamp_goods_due"], Decimal("375.84"))
        self.assertTrue(any(alert.code == "NEW_ACCOUNT" and "6001.05" in alert.message for alert in draft.alerts))

    def test_tab_delimited_training_zip_and_next_period_ledger(self):
        history, filings = [LEDGER_COLUMNS], [RETURN_COLUMNS]
        for index, period in enumerate(PERIODS):
            accounts, declarations = _quarter(index, period, {})
            details = [[record[column] for column in LEDGER_COLUMNS] for record in accounts]
            if period == HOLDOUT_PERIOD:
                current = _csv([LEDGER_COLUMNS, *details], "utf-16", delimiter="\t")
                break
            history.extend(details)
            filings.extend([record[column] for column in RETURN_COLUMNS]
                           for rows in declarations.values() for record in rows)
        archive = BytesIO()
        with ZipFile(archive, "w") as bundle:
            bundle.writestr("财务/历史账表.tsv", _csv(history, "gb18030", delimiter="\t"))
            bundle.writestr("税务/历史申报.tsv", _csv(filings, "utf-16", delimiter="\t"))
        ledgers, returns = parse_history_bundle("历史资料.zip", archive.getvalue())
        rules = compile_rules(ledgers, returns, offline=True)
        draft = execute(parse_ledger("本期余额表.TSV", current), rules)
        amounts = {line.field: line.amount for line in draft.lines}
        self.assertEqual(amounts["vat_due"], Decimal("130176.00"))
        self.assertEqual(amounts["stamp_goods_due"], Decimal("375.84"))
        self.assertTrue(any(item.code == "NEW_ACCOUNT" and "6001.05" in item.message for item in draft.alerts))

        quoted = _csv([LEDGER_COLUMNS, ["2026M01", "0010", "银行存款\t备用金", "2,345.67", 0]],
                      delimiter="\t")
        row = parse_ledger("余额表.tsv", quoted).accounts["0010"]
        self.assertEqual((row.name, row.debit), ("银行存款\t备用金", Decimal("2345.67")))
        with self.assertRaisesRegex(ValueError, "TSV 第 2 行格式无效"):
            parse_ledger("余额表.tsv", _csv([LEDGER_COLUMNS], delimiter="\t") + b'2026M01\t0010\t"unclosed')

    def test_csv_preserves_account_codes_and_checks_profit_period_and_invalid_rows(self):
        rows = [LEDGER_COLUMNS, ["2026M01", "0010", "银行存款,备用金", "2,345.67", ""]]
        ledger = parse_ledger("余额表.csv", _csv(rows))
        self.assertEqual(ledger.accounts["0010"].name, "银行存款,备用金")
        self.assertEqual(ledger.accounts["0010"].debit, Decimal("2345.67"))
        self.assertEqual(ledger.accounts["0010"].credit, 0)
        profit = _csv([["项目", "本月金额"], ["营业收入", "100,200.50"]])
        self.assertEqual(parse_ledger("利润表2026M01.csv", profit).revenue(), Decimal("100200.50"))
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledger("余额表2026M02.csv", _csv(rows))
        with self.assertRaisesRegex(ValueError, "第 2 行格式无效"):
            parse_ledger("余额表.csv", _csv([LEDGER_COLUMNS]) + b'2026M01,0010,"unclosed')
        with self.assertRaisesRegex(ValueError, "无效字符"):
            parse_ledger("余额表.csv", _csv(rows, "utf-16-le"))

    def test_explicit_taxpayer_header_and_column_are_checked_and_not_stored_raw(self):
        identifier = "91310000000000001A"
        expected = taxpayer_fingerprint(identifier)
        front = [[f"纳税人识别号（统一社会信用代码）：{identifier.lower()}"]]
        body = [[*LEDGER_COLUMNS, "统一社会信用代码"], ["2026M01", "6001.01", "收入", 0, 100, identifier]]
        self.assertEqual(parse_ledger("余额表.xlsx", _xlsx("余额表", [*front, *body])).taxpayer, expected)
        body[-1][-1] = "91310000000000001B"
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            parse_ledger("余额表.csv", _csv([*front, *body]))
        body[-1][-1] = 913100000000000010
        with self.assertRaisesRegex(ValueError, "须保留为完整文本"):
            parse_ledger("余额表.xlsx", _xlsx("余额表", body))

    def test_grouped_ledger_uses_period_movements_and_excludes_parent_totals(self):
        header = [
            ["科目编号", "科目名称", "本期发生额", None, "本年累计", None],
            [None, None, "借方", "贷方", "借方", "贷方"],
        ]
        rows = [
            ["6001", "主营业务收入", 0, 100, 0, 300],
            ["6001.01", "货物收入", 0, 80, 0, 200],
            ["6001.02", "服务收入", 0, 20, 0, 100],
        ]
        ledger = parse_ledger("总账2025Q2.xlsx", _xlsx("余额表", [*header, *rows]))
        self.assertEqual(set(ledger.accounts), {"6001.01", "6001.02"})
        self.assertEqual(ledger.revenue(), Decimal("100.00"))
        rows[0][3] = 90
        with self.assertRaisesRegex(ValueError, "父级科目"):
            parse_ledger("总账2025Q2.xlsx", _xlsx("余额表", [*header, *rows]))

    def test_grouped_comparison_amounts_are_neither_current_nor_opening(self):
        rows = [
            ["科目编号", "科目名称", "年初余额", None, "期初余额", None, "本月发生额", None,
             "上月发生额", None, "上年同期发生额", None, "本年累计", None, "期末余额", None],
            [None, None, *(["借方", "贷方"] * 2), *(["借方发生额", "贷方发生额"] * 4), "借方", "贷方"],
            ["6001.01", "主营业务收入", 0, 9999, 0, 9999, 3, 100, 0, 7750, 0, 9099, 0, 400, 0, 500],
            ["2221.08", "应交税费-增值税留抵税额", 200, 0, 25, 0, 0, 0, 90, 20, 888, 10, 100, 90, 50, 0],
        ]
        formats = (("余额表2025M02.xlsx", _xlsx("余额表", rows)), ("余额表2025M02.csv", _csv(rows)),
                   ("余额表2025M02.tsv", _csv(rows, delimiter="\t")))
        for filename, content in formats:
            with self.subTest(filename=filename):
                ledger = parse_ledger(filename, content)
                self.assertFalse(ledger.cumulative)
                self.assertEqual(ledger.revenue(), Decimal(97))
                self.assertEqual(ledger.opening_balances, {"2221.08": Decimal(25)})

        grid = read_ledger_grid("科目余额表", list(map(tuple, rows)), {"2025M02"})
        self.assertEqual((grid[0]["本期借方发生额"], grid[0]["本期贷方发生额"], grid[1]["期初借方余额"]), (3, 100, 25))
        with self.assertRaisesRegex(ValueError, "所属期口径不一致"):
            parse_ledger("余额表2025Q2.xlsx", formats[0][1])

    def test_same_debit_credit_labels_do_not_promote_prior_period_to_current(self):
        data = _xlsx("总账", [
            ["科目编号", "科目名称", "上期发生额", None, "本年累计发生额", None],
            [None, None, "借方发生额", "贷方发生额", "借方发生额", "贷方发生额"],
            ["6001.01", "主营业务收入", 3, 20, 5, 150],
        ])
        ledger = parse_ledger("总账2025M02.xlsx", data)
        self.assertTrue(ledger.cumulative)
        self.assertEqual(ledger.revenue(), Decimal(145))
        with self.assertRaisesRegex(ValueError, "本月、本季发生额口径冲突"):
            parse_ledger("余额表2025M02.xlsx", _xlsx("总账", [
                ["科目编号", "科目名称", "本月借方发生额", "本季度贷方发生额"],
                ["6001.01", "主营业务收入", 3, 20],
            ]))

    def test_flat_codes_with_parent_column_train_and_execute_without_counting_summaries(self):
        imported = []
        for original in self.ledgers:
            revenue = [account for account in original.accounts.values() if account.code.startswith("6001")]
            rows = [
                ["科目编号", "科目全称", "上级科目编号", "借方发生额", "贷方发生额"],
                *[[account.code, account.name, 6001 if account in revenue else None, account.debit, account.credit]
                  for account in original.accounts.values()],
                [6001, "主营业务收入", None, sum(item.debit for item in revenue), sum(item.credit for item in revenue)],
            ]
            with self.subTest(period=original.period):
                parsed = parse_ledger(f"余额表{original.period}.xlsx", _xlsx("余额表", rows))
                self.assertEqual(parsed, original)
                imported.append(parsed)
        rules = compile_rules(imported[:-1], self.declarations, offline=True)
        self.assertNotIn("6001", rules.account_catalog)
        draft = execute(imported[-1], rules)
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), Decimal("130176.00"))
        self.assertTrue(any(item.code == "NEW_ACCOUNT" and "600105" in item.message for item in draft.alerts))

    def test_level_only_balances_scope_training_and_next_period_to_leaf_accounts(self):
        imported = []
        for original in self.ledgers:
            revenue = [account for account in original.accounts.values() if account.code.startswith("6001")]
            rows = [
                ["科目编号", "科目全称", "科目级次", "借方发生额", "贷方发生额"],
                *[[account.code, account.name, "二级" if account in revenue else 1, account.debit, account.credit]
                  for account in original.accounts.values()],
                [6001, "主营业务收入", 1, sum(item.debit for item in revenue), sum(item.credit for item in revenue)],
            ]
            parsed = parse_ledger(f"余额表{original.period}.xlsx", _xlsx("余额表", rows))
            self.assertEqual(parsed, original)
            imported.append(parsed)
        rules = compile_rules(imported[:-1], self.declarations, offline=True)
        self.assertNotIn("6001", rules.account_catalog)
        draft = execute(imported[-1], rules)
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), Decimal("130176.00"))
        self.assertTrue(any(item.code == "NEW_ACCOUNT" and "600105" in item.message for item in draft.alerts))

    def test_level_columns_parse_shuffled_rows_and_check_ambiguous_prefixes(self):
        period = "2025Q2"
        header = [*LEDGER_COLUMNS, "科目级次"]
        root = [period, "6001", "主营业务收入", 5, 100, "第一级"]
        branch = [period, "600101", "华东销售", 3, 80, 2]
        leaf = [period, "60010101", "货物销售", 3, 80, "３级"]
        sibling = [period, "600102", "技术服务", 2, 20, "2.0"]
        rows = [leaf, sibling, root, branch]
        ledger = parse_ledger("余额表.csv", _csv([header, *rows]))
        self.assertEqual(set(ledger.accounts), {"60010101", "600102"})
        self.assertEqual(ledger.revenue(), Decimal("95.00"))
        data = json.dumps([dict(zip(header, row)) for row in rows]).encode()
        self.assertEqual(parse_ledger("余额表.json", data), ledger)
        self.assertEqual(set(parse_ledger("余额表.csv", _csv([header, leaf, sibling])).accounts),
                         {"60010101", "600102"})
        second_root = [period, "60010", "其他一级科目", 0, 0, 1]
        self.assertEqual(set(parse_ledger("余额表.csv", _csv([header, root, second_root])).accounts),
                         {"6001", "60010"})
        for inconsistent, message in (
            ([root, leaf], "无法确定唯一上一级"),
            ([root, second_root, branch], "无法确定唯一上一级"),
            ([root, branch[:-1] + [None]], "缺少科目级次"),
            ([root, branch[:-1] + ["2.5"]], "级次须为"),
            ([root, branch, leaf, sibling[:3] + [1, 20, "2.0"]], "与下级发生额不符"),
        ):
            with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                parse_ledger("余额表.csv", _csv([header, *inconsistent]))

    def test_auxiliary_details_can_be_retained_in_source_workbooks_for_training_and_forecast(self):
        imported = []
        for original in self.ledgers:
            rows = [[*LEDGER_COLUMNS, "辅助核算组合"]]
            for account in original.accounts.values():
                detail = [original.period, account.code, account.name, account.debit, account.credit]
                if account.code == "600101":
                    first = [original.period, account.code, "", Decimal(0), Decimal(1)]
                    second = [original.period, account.code, account.name, account.debit, account.credit - 1]
                    rows.extend([first + ["验收客户甲"], second + ["验收客户乙"]])
                rows.append(detail + ["科目合计" if account.code == "600101" else None])
            parsed = parse_ledger("企业余额表.xlsx", _xlsx("余额表", rows))
            self.assertEqual(parsed, original)
            imported.append(parsed)
        rules = compile_rules(imported[:-1], self.declarations, offline=True)
        self.assertNotIn("验收客户", rules.model_dump_json())
        draft = execute(imported[-1], rules)
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), Decimal("130176.00"))
        self.assertTrue(any(item.code == "NEW_ACCOUNT" and "600105" in item.message for item in draft.alerts))

    def test_auxiliary_subtotal_requires_unique_details_and_matching_debit_and_credit(self):
        period = "2026Q1"
        header = [*LEDGER_COLUMNS, "辅助核算"]
        total = [period, "600101", "货物收入", 5, 100, ""]
        first = [period, "600101", "", 2, 60, "客户甲"]
        second = [period, "600101", "货物收入", 3, 40, "客户乙"]
        ledger = parse_ledger("含辅助核算.csv", _csv([header, first, total, second]))
        data = json.dumps([dict(zip(header, row)) for row in (first, total, second)]).encode()
        self.assertEqual(parse_ledger("含辅助核算.json", data), ledger)
        self.assertEqual((ledger.accounts["600101"].debit, ledger.accounts["600101"].credit), (5, 100))
        for rows, message in (
            ([first, second], "缺少可核对的科目合计行"),
            ([total, first, first], "辅助核算明细标识重复"),
            ([total, first, total[:-1] + ["合计"]], "科目编码 600101 重复"),
            ([total, first, [*second[:3], 4, 41, second[5]]], "借贷发生额与科目合计不符"),
            ([total, [*first[:2], "服务收入", *first[3:]], second], "名称或级次信息冲突"),
        ):
            with self.subTest(message=message), self.assertRaisesRegex(ValueError, message) as error:
                parse_ledger("含辅助核算.csv", _csv([header, *rows]))
            self.assertNotIn("客户", str(error.exception))

    def test_currency_totals_and_scaled_units_train_and_forecast_in_yuan(self):
        imported = []
        for original in self.ledgers:
            rows = [["币别：所有币别 记账本位币：人民币"], ["金额单位", "万元"],
                    [*LEDGER_COLUMNS, "币别"]]
            for account in original.accounts.values():
                data = [original.period, account.code, account.name]
                rows.append(data + [0, 999, "USD"])
                rows.append(data + [str(account.debit / 10000), str(account.credit / 10000), "综合本位币"])
                rows.append(data + [0, 222, "人民币"])
            parsed = parse_ledger("企业余额表.xlsx", _xlsx("余额表", rows))
            self.assertEqual(parsed, original)
            imported.append(parsed)
        draft = execute(imported[-1], compile_rules(imported[:-1], self.declarations, offline=True))
        self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), Decimal("130176.00"))
        self.assertTrue(any(item.code == "NEW_ACCOUNT" and "600105" in item.message for item in draft.alerts))

    def test_formula_subtotals_are_checked_against_independent_detail_amounts(self):
        period = "2026M01"
        rows = [
            [*LEDGER_COLUMNS, "辅助核算"],
            [period, "6001", "主营业务收入", "=D3", "=E3"],
            [period, "6001.01", "货物销售", "=SUM(D4:D5)", "=SUM(E4:E5)"],
            [period, "6001.01", "", 2, 60, "客户甲"],
            [period, "6001.01", "", 3, 40, "客户乙"],
            [None, "合计", None, "=D2", "=E2"],
        ]
        workbook = _xlsx("余额表", rows)
        caches = {"D2": "5", "E2": "100", "D3": "5", "E3": "100"}
        ledger = parse_ledger("余额表.xlsx", _with_formula_caches(workbook, caches))
        self.assertEqual(set(ledger.accounts), {"6001.01"})
        self.assertEqual(ledger.revenue(), Decimal("95.00"))
        for values, message in (
            ({}, "汇总公式缺少有效的已保存金额"),
            (caches | {"D3": "6"}, "辅助明细借贷发生额与科目合计不符"),
            (caches | {"E2": "99"}, "父级科目 .*发生额不符"),
        ):
            with self.subTest(values=values), self.assertRaisesRegex(ValueError, message):
                parse_ledger("余额表.xlsx", _with_formula_caches(workbook, values))

        for used_rows, saved, message in (
            ([rows[0], [period, "6001.01", "货物销售", 0, "=1+99"]],
             {"E2": "100"}, "发生额公式缺少可独立核对的明细"),
            ([*rows[:3], [*rows[3][:4], "=50+10", rows[3][-1]], *rows[4:]],
             caches | {"E4": "60"}, "辅助核算明细发生额须为数值"),
        ):
            with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                parse_ledger("余额表.xlsx", _with_formula_caches(_xlsx("余额表", used_rows), saved))

    def test_rejects_irreconcilable_currency_and_unit_declarations(self):
        columns = [*LEDGER_COLUMNS, "币别", "记账本位币", "金额单位"]
        row = ["2026Q1", "600101", "货物收入", "0.000001", "1.002563", "人民币", "CNY", "万元"]
        rows = [columns, row]
        parsed = parse_ledger("余额表.csv", _csv(rows))
        self.assertEqual((parsed.accounts["600101"].debit, parsed.accounts["600101"].credit),
                         (Decimal("0.01"), Decimal("10025.63")))
        self.assertEqual(parse_ledger("余额表.json", json.dumps([dict(zip(columns, row))]).encode()), parsed)
        for data, message in (
            ([columns, [*row[:5], "USD", "人民币", "元"]], "人民币口径"),
            ([columns, [*row[:5], "综合本位币", "USD", "人民币万元"]], "人民币口径"),
            ([columns, [*row[:5], "综合本位币", "", "万元"]], "人民币口径"),
            ([columns, [*row[:5], "", "USD", "元"]], "记账本位币为外币"),
            ([columns, row, [row[0], "600102", *row[2:7], "元"]], "金额单位不一致"),
            ([columns, [*row[:5], "人民币汇总", "", "万元"], [row[0], "600102", *row[2:5], "USD", "", ""]],
             "部分科目缺少人民币汇总行"),
            ([columns, [*row[:3], "0.0000001", *row[4:]]], "最多保留两位小数"),
        ):
            with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                parse_ledger("余额表.csv", _csv(data))
        headers = [["编制单位：华东公司"], ["单位", "华东公司"], ["金额单位（人民币千元）"], LEDGER_COLUMNS,
                   [*row[:3], 0, "1.00425"]]
        self.assertEqual(parse_ledger("余额表.xlsx", _xlsx("余额表", headers)).revenue(), Decimal("1004.25"))
        with self.assertRaisesRegex(ValueError, "非人民币币别"):
            parse_ledger("余额表.xlsx", _xlsx("余额表", [["币别：美元"], *headers]))

    def test_explicit_json_hierarchy_requires_valid_links_and_totals(self):
        period = "2025Q2"

        def parse(rows):
            records = [{"期间": period, "科目编码": code, "科目名称": code, "上级科目编码": parent,
                        "本期借方发生额": debit, "本期贷方发生额": credit}
                       for code, parent, debit, credit in rows]
            return parse_ledger("余额表.json", json.dumps(records).encode())

        root = ("6001", None, 5, 100)
        branch = ("600101", "6001", 3, 80)
        leaf = ("60010101", "600101", 3, 80)
        sibling = ("600102", "6001", 2, 20)
        ledger = parse([leaf, sibling, root, branch])
        self.assertEqual(set(ledger.accounts), {"60010101", "600102"})
        self.assertEqual(ledger.revenue(), Decimal("95.00"))
        for rows, message in (
            ([root, leaf], "不在本期余额表"),
            ([root, branch, leaf, ("600102", "6001", 1, 20)], "与下级发生额不符"),
            ([("6001", "600101", 0, 0), ("600101", "6001", 0, 0)], "存在循环"),
            ([root, ("6001.01", "6002", 5, 100), ("6002", None, 5, 100)], "编码层级.*冲突"),
        ):
            with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                parse(rows)

    def test_ledger_cumulative_only_is_not_taken_as_current(self):
        data = _xlsx("总账", [
            ["科目编号", "科目名称", "本年累计", None],
            [None, None, "借方发生额", "贷方发生额"],
            ["6001.01", "主营业务收入", 0, 100],
        ])
        ledger = parse_ledger("总账2025Q2.xlsx", data)
        self.assertTrue(ledger.cumulative)
        self.assertEqual(ledger.accounts["6001.01"].credit, 100)

    def test_reject_duplicate_tax_field_across_uploads(self):
        with self.assertRaisesRegex(ValueError, "申报栏位重复"):
            compile_rules(self.ledgers[:-1], [*self.declarations, self.declarations[0]], offline=True)

    def test_unknown_historical_tax_field_is_explicitly_flagged(self):
        first = self.declarations[0]
        unfamiliar = "stamp_lease_due"
        separate = replace(first, amounts={unfamiliar: Decimal("10.00")})
        rules = compile_rules(self.ledgers[:-1], [*self.declarations, separate], offline=True)
        self.assertEqual(rules.historical_unmapped_fields, [unfamiliar])
        result = execute(self.ledgers[-1], rules)
        self.assertTrue(any(alert.code == "UNMAPPED_RETURN_FIELD" and unfamiliar in alert.message
                            for alert in result.alerts))

    def test_workspace_preserves_good_rules_after_failed_update(self):
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            company = workspace_key("本地公司")
            self.assertIsNone(load_workspace_rules(root, company))
            save_workspace_rules(root, company, self.rules)
            partial = self.rules.model_copy(deep=True)
            partial.unresolved_fields.append(partial.rules.pop().field)
            with self.assertRaisesRegex(ValueError, "覆盖有所退化"):
                save_workspace_rules(root, company, partial)
            self.assertEqual(load_workspace_rules(root, company), self.rules)
            self.assertIsNone(load_workspace_rules(root, workspace_key("另一家本地公司")))
