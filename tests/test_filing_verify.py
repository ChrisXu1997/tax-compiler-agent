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

from cli import read_ledger, read_return
from core.data_io import parse_return
from core.filing_workflow import compile_company_rules
from core.filing_verify import compare_filed, comparison_xlsx, split_filed
from core.rule_compiler import compile_rules, save_rules
from core.schema import STAMP, VAT, VAT_PAYABLE, VAT_PREPAYMENT, VAT_SMALL_UNIFIED
from core.tax_executor import execute, render_workpaper
from core.taxpayer import taxpayer_fingerprint
from core.workspace import parse_rulebook, save_rulebook, save_workspace_rulebook, workspace_key
from mock_data_generator import HOLDOUT_PERIOD, TRAINING_PERIODS, generate_mock_data, ledger_path, return_path
from test_small_vat import CURRENT, PERIODS, TAXED, learn, ledger, ledger_excel, output, tax_excel, tax_form
from test_unified_vat import unified_bytes

PROJECT = Path(__file__).resolve().parents[1]
COMPANY_A = "91310000000000001A"
COMPANY_B = "91310000000000001B"


class FilingVerificationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = TemporaryDirectory()
        cls.addClassCleanup(tmp.cleanup)
        cls.root = Path(tmp.name)
        generate_mock_data(cls.root)
        training = [read_ledger(ledger_path(cls.root, period)) for period in TRAINING_PERIODS]
        reports = [read_return(return_path(cls.root, period)) for period in TRAINING_PERIODS]
        cls.rules = compile_rules(training, reports, offline=True)
        cls.rule_file = cls.root / "rules.json"
        save_rules(cls.rule_file, cls.rules)
        cls.draft = execute(read_ledger(ledger_path(cls.root, HOLDOUT_PERIOD)), cls.rules)
        cls.filed = read_return(return_path(cls.root, HOLDOUT_PERIOD))

    def test_holdout_preserves_full_declared_amount_and_detects_uncovered_rows(self):
        result = compare_filed(self.draft, [self.filed])
        self.assertFalse(result.reconciled)
        self.assertEqual(result.counts, {"一致": 7, "草稿待补": 4, "金额有差异": 1})
        rows = {row.field: row for row in result.rows}
        self.assertEqual(rows["vat_due"].draft, Decimal("130176.00"))
        self.assertEqual(rows["vat_due"].filed, Decimal("151776.00"))
        self.assertEqual(rows["vat_due"].delta, Decimal("-21600.00"))
        self.assertNotIn("stamp_booked", rows)
        self.assertEqual(rows["stamp_rights_due"].filed, Decimal("108.00"))
        self.assertEqual(result.rules_digest, self.draft.rule_digest)
        book = load_workbook(BytesIO(comparison_xlsx(result)), data_only=True)
        summary = book["验收摘要"]
        self.assertEqual(summary["B4"].value, self.draft.rule_digest)
        self.assertIn("NEW_ACCOUNT", [row[0] for row in summary.values])
        self.assertEqual(next(row[2] for row in summary.values if row[0] == "NEW_ACCOUNT"), "风险预警")
        book.close()

    def test_incorrect_period_and_partial_tax_are_distinct(self):
        with self.assertRaisesRegex(ValueError, "所属期"):
            compare_filed(self.draft, [replace(self.filed, period="2026Q2")])
        stamp_only = split_filed(self.filed, {STAMP})
        result = compare_filed(self.draft, [stamp_only])
        rows = {row.field: row for row in result.rows}
        self.assertEqual(rows["vat_due"].status, "税种未提供")
        self.assertEqual(rows["stamp_goods_due"].status, "一致")
        with self.assertRaisesRegex(ValueError, "申报栏位重复"):
            compare_filed(self.draft, [stamp_only, stamp_only])

    def test_compares_unified_small_against_next_period_using_existing_legacy_rules(self):
        rules = learn("reduced", TAXED)
        draft = output([ledger("2027Q1", 450000)], rules)
        form = parse_return("2027Q1.xlsx", unified_bytes("2027Q1", 450000, small=True))
        self.assertEqual(form.source_layouts, {VAT_SMALL_UNIFIED})
        comparison = compare_filed(draft, [form])
        self.assertFalse(comparison.reconciled)
        self.assertEqual(comparison.counts, {"一致": 4, "草稿待补": 2})
        self.assertEqual({row.field: row.filed for row in comparison.rows if row.status == "草稿待补"},
                         {VAT_PREPAYMENT.key: 0, VAT_PAYABLE: 4500})
        self.assertTrue(comparison.alerts)
        legacy_draft = output([ledger("2026Q2", 450000)], rules)
        self.assertTrue(compare_filed(legacy_draft, [tax_form("2026Q2", 450000)]).reconciled)
        with self.assertRaisesRegex(ValueError, "纳税人类型"):
            compare_filed(self.draft, [tax_form(HOLDOUT_PERIOD, 450000)])

    def test_returns_are_never_used_to_retrain_and_check_exits_two(self):
        before = self.rule_file.read_bytes()
        target = self.root / "verification"
        result = subprocess.run(
            [sys.executable, "-X", "utf8", "cli.py", "verify",
             "--rules", str(self.rule_file), "--ledger", str(ledger_path(self.root, HOLDOUT_PERIOD)),
             "--filed-returns", str(return_path(self.root, HOLDOUT_PERIOD)), "--output-dir", str(target),
             "--check"],
            cwd=PROJECT, capture_output=True, encoding="utf-8", check=False,
        )
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn("金额有差异 1 栏", result.stdout)
        self.assertEqual(len(list(target.glob("*_comparison.xlsx"))), 1)
        self.assertEqual(before, self.rule_file.read_bytes())

    def test_blind_test_rejects_training_overlap_and_writes_drafts_before_opening_actual(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            mixed, history = root / "overlapping.zip", root / "historical.zip"
            for bundle, periods in ((history, TRAINING_PERIODS), (mixed, (*TRAINING_PERIODS, HOLDOUT_PERIOD))):
                with ZipFile(bundle, "w") as archive:
                    for period in periods:
                        for source in (ledger_path(self.root, period), return_path(self.root, period)):
                            archive.write(source, source.name)
            outputs = root / "verification"

            def run(bundle, filed):
                return subprocess.run(
                    [sys.executable, "-X", "utf8", "cli.py", "blind-test", "--offline", "--bundle", bundle,
                     "--ledger", ledger_path(self.root, HOLDOUT_PERIOD), "--filed-returns", filed,
                     "--output-dir", outputs], cwd=PROJECT, capture_output=True, encoding="utf-8", timeout=40,
                )

            rejected = run(mixed, return_path(self.root, HOLDOUT_PERIOD))
            self.assertEqual(rejected.returncode, 1)
            self.assertIn(f"重叠或之后的期间：{HOLDOUT_PERIOD}", rejected.stderr)
            self.assertFalse(outputs.exists())

            missing = run(history, root / "absent.xlsx")
            self.assertEqual(missing.returncode, 1)
            self.assertIn("absent.xlsx", missing.stderr)
            preceding, = outputs.iterdir()
            self.assertTrue((preceding / f"{HOLDOUT_PERIOD}_draft.xlsx").is_file())
            self.assertFalse(list(preceding.glob("*_comparison.xlsx")))

            compared = run(history, return_path(self.root, HOLDOUT_PERIOD))
            self.assertEqual(compared.returncode, 2, compared.stdout + compared.stderr)
            self.assertIn("金额有差异 1 栏", compared.stdout)
            validated, = set(outputs.iterdir()) - {preceding}
            self.assertEqual((preceding / "rules.json").read_bytes(), (validated / "rules.json").read_bytes())
            learned, = parse_rulebook((validated / "rules.json").read_bytes())
            self.assertEqual(learned.periods, list(TRAINING_PERIODS))
            self.assertEqual(len(list(validated.glob("*_comparison.xlsx"))), 1)

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_blind_test_keeps_workspace_rules_and_exports_independent_results(self):
        key = workspace_key("默认企业")
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"), patch(
            "core.rule_compiler.model_configured", return_value=False,
        ):
            root = Path(directory) / "dev-workspaces"
            save_workspace_rulebook(root, key, (self.rules,))
            workspace = root / key / "rules.json"
            before = workspace.read_bytes()
            app = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            current = ledger_path(self.root, HOLDOUT_PERIOD)
            actual = return_path(self.root, HOLDOUT_PERIOD)
            mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            app.file_uploader(key="blind_ledger").set_value([(current.name, current.read_bytes(), mime)])
            app.file_uploader(key="blind_filed").set_value([(actual.name, actual.read_bytes(), mime)])

            def history(periods):
                output = BytesIO()
                with ZipFile(output, "w") as archive:
                    for period in periods:
                        for path in (ledger_path(self.root, period), return_path(self.root, period)):
                            archive.write(path, path.name)
                return "历史.zip", output.getvalue(), "application/zip"

            app.file_uploader(key="blind_history").set_value(history(TRAINING_PERIODS))
            next(button for button in app.button if button.label == "运行独立盲测").click().run()
            self.assertFalse(app.exception)
            self.assertTrue(any("独立盲测待复核" in warning.value for warning in app.warning))
            report, contents = app.session_state.blind_result
            self.assertFalse(report.passed)
            self.assertEqual(report.comparisons[0][1].counts["金额有差异"], 1)
            with ZipFile(BytesIO(contents)) as archive:
                self.assertEqual(parse_rulebook(archive.read("rules.json"))[0].periods, list(TRAINING_PERIODS))
                self.assertEqual(len([name for name in archive.namelist() if name.endswith("_comparison.xlsx")]), 1)
                self.assertIn("待复核", archive.read("验收摘要.txt").decode())
            self.assertEqual(workspace.read_bytes(), before)

            app.file_uploader(key="blind_history").set_value(history((*TRAINING_PERIODS, HOLDOUT_PERIOD)))
            next(button for button in app.button if button.label == "运行独立盲测").click().run()
            self.assertTrue(any("重叠或之后的期间" in error.value for error in app.error))
            self.assertFalse(any("下载盲测规则" in item.label for item in app.get("download_button")))
            self.assertEqual(workspace.read_bytes(), before)

    def test_exact_amounts_pass_with_filing_notes_but_fail_with_tax_burden_risk(self):
        ruleset, = learn("reduced", TAXED)
        period = "2026Q2"
        amount = 450000
        book = ledger(period, amount)
        filed = tax_form(period, amount)
        with TemporaryDirectory() as directory:
            root = Path(directory)
            ledger_file, filed_file, rule_file = (root / name for name in ("账表.zip", "申报.xlsx", "rules.json"))
            with ZipFile(ledger_file, "w") as archive:
                archive.writestr("科目余额表.xlsx", ledger_excel(period, amount))
                archive.writestr("现金流量表.csv", ("现金流量表\n项目,本期金额\n经营活动产生的现金流量,120\n"
                                                      "投资活动产生的现金流量,15\n").encode("utf-8"))
            filed_file.write_bytes(tax_excel(period, amount))
            args = [sys.executable, "-X", "utf8", "cli.py", "verify", "--rules", rule_file,
                    "--ledger", ledger_file, "--filed-returns", filed_file, "--output-dir", root, "--check"]
            for rule, expected in (
                (ruleset, 0), (ruleset.model_copy(update={"historical_tax_burden": {VAT: Decimal("0.005")}}), 2),
            ):
                with self.subTest(expected=expected):
                    draft = execute(book, rule)
                    comparison = compare_filed(draft, [filed])
                    self.assertTrue(comparison.reconciled)
                    self.assertEqual(comparison.passed, expected == 0)
                    self.assertEqual(draft.has_risks, expected != 0)
                    note = next(alert for alert in draft.alerts if alert.code == "VAT_SMALL_REVIEW")
                    self.assertEqual(note.label, "填报说明")
                    workpaper = render_workpaper(draft, rule)
                    self.assertIn("## 填报说明", workpaper)
                    self.assertNotIn("🔴 VAT", workpaper)
                    save_rules(rule_file, rule)
                    result = subprocess.run(args, cwd=PROJECT, capture_output=True, encoding="utf-8", timeout=30)
                    self.assertEqual(result.returncode, expected, result.stdout + result.stderr)
                    self.assertIn("现金流量表.csv", result.stderr)
                    report = load_workbook(next(root.glob("*_comparison.xlsx")), data_only=True)
                    summary = {row[0]: row[1:] for row in report["验收摘要"].values}
                    self.assertEqual(summary["逐栏验收"][0], "通过" if expected == 0 else "待复核")
                    self.assertEqual(summary["VAT_SMALL_REVIEW"][1], "填报说明")
                    if expected:
                        self.assertEqual(summary["BURDEN_DRIFT"][1], "风险预警")
                    report.close()

    def test_legacy_small_category_offsets_fail_strict_comparison_with_equal_totals(self):
        services = (22000, 38000, 31000, 47000)
        historical = list(zip(PERIODS, TAXED, services))
        rules = compile_company_rules([ledger(*row) for row in historical],
                                      [tax_form(*row) for row in historical], offline=True)
        current = (CURRENT, 450000, 80000)
        draft = output([ledger(*current)], rules)
        exact = tax_form(*current)
        exact_report = compare_filed(draft, [exact])
        self.assertTrue(exact_report.passed)
        exempt_tax = next(row for row in exact_report.rows if row.field == "vat_small_row_18_services")
        self.assertEqual((exempt_tax.draft, exempt_tax.filed, exempt_tax.status), (0, 0, "一致"))
        missing_field = "vat_small_historical_due_services"
        partial = replace(exact, amounts={key: value for key, value in exact.amounts.items() if key != missing_field})
        partial_report = compare_filed(draft, [partial])
        self.assertFalse(partial_report.passed)
        self.assertEqual(next(row.status for row in partial_report.rows if row.field == "vat_small_row_20_services"),
                         "申报栏位缺失")

        workbook = load_workbook(BytesIO(tax_excel(*current)))
        for row in workbook.active.iter_rows(min_row=5):
            code = str(row[2].value).split("=")[0]
            if code in {"15", "20", "22"}:
                row[3].value += 100
                row[4].value -= 100
        conflicting = BytesIO()
        workbook.save(conflicting)
        workbook.close()
        report = compare_filed(draft, [parse_return("实际申报.xlsx", conflicting.getvalue())])
        self.assertFalse(report.passed)
        rows = {row.field: row for row in report.rows}
        for key in ("vat_small_gross", "vat_small_relief", "vat_due"):
            self.assertEqual(rows[key].status, "一致")
        self.assertEqual({key: row.delta for key, row in rows.items() if row.status == "金额有差异"}, {
            "vat_small_row_15_goods": Decimal(-100), "vat_small_row_15_services": Decimal(100),
            "vat_small_row_20_goods": Decimal(-100), "vat_small_row_20_services": Decimal(100),
        })

        with TemporaryDirectory() as directory:
            root = Path(directory)
            ledger_file, filed_file, rule_file = (root / name for name in ("账表.xlsx", "申报.xlsx", "rules.json"))
            ledger_file.write_bytes(ledger_excel(*current))
            filed_file.write_bytes(conflicting.getvalue())
            save_rulebook(rule_file, rules)
            result = subprocess.run(
                [sys.executable, "-X", "utf8", "cli.py", "verify", "--rules", rule_file,
                 "--ledger", ledger_file, "--filed-returns", filed_file, "--output-dir", root, "--check"],
                cwd=PROJECT, capture_output=True, encoding="utf-8", timeout=30,
            )
            self.assertEqual(result.returncode, 2, result.stdout + result.stderr)
            self.assertIn("金额有差异 4 栏", result.stdout)
            workbook = load_workbook(next(root.glob("*_comparison.xlsx")), data_only=True)
            try:
                detail = {row[1]: row for row in workbook["申报金额对照"].iter_rows(min_row=2, values_only=True)}
                self.assertEqual(detail["vat_small_row_20_services"][3:], (800, 700, 100, "金额有差异"))
            finally:
                workbook.close()

    def test_taxpayer_check_blocks_different_ledgers_and_filed_returns(self):
        fingerprint = taxpayer_fingerprint(COMPANY_A)
        other = taxpayer_fingerprint(COMPANY_B)
        ledger = read_ledger(ledger_path(self.root, HOLDOUT_PERIOD))
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            execute(replace(ledger, taxpayer=other), self.rules.model_copy(update={"taxpayer": fingerprint}))
        draft = execute(replace(ledger, taxpayer=fingerprint), self.rules)
        with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
            compare_filed(draft, [split_filed(replace(self.filed, taxpayer=other), {STAMP})])

    def test_bound_cli_rejects_mixed_history_and_wrong_company_before_cache_writes(self):
        fingerprint = taxpayer_fingerprint(COMPANY_A)
        training = [read_ledger(ledger_path(self.root, period)) for period in TRAINING_PERIODS]
        historical = [read_return(return_path(self.root, period)) for period in TRAINING_PERIODS]
        training[0] = replace(training[0], taxpayer=fingerprint)
        with patch("core.rule_compiler._llm_decisions") as model:
            with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
                compile_company_rules(training, [replace(historical[0], taxpayer=taxpayer_fingerprint(COMPANY_B)),
                                                 *historical[1:]], offline=False)
            model.assert_not_called()
        with TemporaryDirectory() as folder:
            root = Path(folder)
            rules_path = root / "rules.json"
            save_rulebook(rules_path, compile_company_rules(training, historical, offline=True))
            before = rules_path.read_bytes()
            self.assertEqual(parse_rulebook(before)[0].taxpayer, fingerprint)
            self.assertNotIn(COMPANY_A.encode(), before)
            with self.assertRaisesRegex(ValueError, "纳税人识别号不一致"):
                save_rulebook(rules_path, (self.rules.model_copy(update={"taxpayer": taxpayer_fingerprint(COMPANY_B)}),))
            self.assertEqual(rules_path.read_bytes(), before)

            current = root / f"{HOLDOUT_PERIOD}.json"
            records = json.loads(ledger_path(self.root, HOLDOUT_PERIOD, ".json").read_bytes())
            records[0]["纳税人识别号"] = COMPANY_B
            current.write_text(json.dumps(records, ensure_ascii=False), encoding="utf-8")
            cache = root / "cumulative.json"
            out = root / "drafts"
            command = [sys.executable, "-X", "utf8", "cli.py", "execute", "--ledger", current,
                       "--rules", rules_path, "--cumulative-state", cache, "--output-dir", out]
            bad = subprocess.run(command, cwd=PROJECT, capture_output=True, encoding="utf-8", timeout=40)
            self.assertEqual(bad.returncode, 1)
            self.assertIn("纳税人识别号不一致", bad.stderr)
            self.assertNotIn(COMPANY_B, bad.stderr)
            self.assertFalse(cache.exists())
            self.assertFalse(out.exists())

            records[0]["纳税人识别号"] = COMPANY_A
            current.write_text(json.dumps(records, ensure_ascii=False), encoding="utf-8")
            good = subprocess.run(command, cwd=PROJECT, capture_output=True, encoding="utf-8", timeout=40)
            self.assertEqual(good.returncode, 0, good.stderr)
            self.assertTrue((out / f"{HOLDOUT_PERIOD}_draft.xlsx").exists())

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_compares_after_draft_and_retains_persisted_rules(self):
        key = workspace_key("默认企业")
        with TemporaryDirectory() as temporary, patch("core.workspace.WORKSPACE_ROOT", Path(temporary) / "workspaces"):
            root = Path(temporary) / "dev-workspaces"
            save_workspace_rulebook(root, key, (self.rules,))
            rule_path = root / key / "rules.json"
            original = rule_path.read_bytes()
            app = AppTest.from_file(str(PROJECT / "dev_console.py")).run()
            self.assertFalse(any(item.label == "同期已申报税表" for item in app.file_uploader))
            current = ledger_path(self.root, HOLDOUT_PERIOD, ".json")
            app.file_uploader(key=f"current_ledger_{key}").set_value([
                (current.name, current.read_bytes(), "application/json")
            ]).run()
            original_draft = app.dataframe[0].value.copy()
            filed = return_path(self.root, HOLDOUT_PERIOD, ".json")
            holdout_rows = json.loads(filed.read_bytes())
            prior_rows = json.loads(return_path(self.root, TRAINING_PERIODS[-1], ".json").read_bytes())
            uploader = next(item for item in app.file_uploader if item.label == "同期已申报税表")
            data = json.dumps([*prior_rows, *holdout_rows]).encode("utf-8")
            uploader.set_value([("多期申报.json", data, "application/json")]).run()
            self.assertFalse(app.exception)
            self.assertTrue(app.dataframe[0].value.equals(original_draft))
            self.assertTrue(any("其他申报栏位未纳入本份对照" in caption.value for caption in app.caption))
            row = app.dataframe[2].value.set_index("栏位").loc["增值税应纳税额"]
            self.assertEqual(row["结果"], "金额有差异")
            self.assertEqual(row["差额（元）"], "-21,600.00")
            prior = json.dumps(prior_rows).encode("utf-8")
            uploader = next(item for item in app.file_uploader if item.label == "同期已申报税表")
            uploader.set_value([("上期申报.json", prior, "application/json")]).run()
            self.assertTrue(any("没有与 2026Q1" in item.value for item in app.error))
            self.assertFalse(any(item.label == "下载申报对照报告" for item in app.get("download_button")))
            self.assertEqual(original, rule_path.read_bytes())
