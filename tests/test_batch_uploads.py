from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED, ZipInfo

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest

from core.data_io import (
    LEDGER_COLUMNS, RETURN_COLUMNS, parse_history_bundle, parse_ledger, parse_ledger_uploads, parse_ledgers,
    parse_return, parse_returns,
)
from core.schema import LEDGER_SOURCE, PROFIT_SOURCE, STAMP_MAIN
from core.taxpayer import TAXPAYER_COLUMN, TAXPAYER_NAME_COLUMN
from core.workspace import workspace_key
from mock_data_generator import HOLDOUT_PERIOD, PERIODS, RIGHTS_CODE, TRAINING_PERIODS, _quarter
from test_vat_carry import XLSX_MIME

ROOT = Path(__file__).resolve().parents[1]
ZIP_MIME = "application/zip"


def _workbook(sheets):
    book = Workbook()
    book.remove(book.active)
    for title, rows in sheets.items():
        sheet = book.create_sheet(title)
        for row in rows:
            sheet.append(row)
    output = BytesIO()
    book.save(output)
    return output.getvalue()


def _zip(files):
    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        for name, data in files:
            archive.writestr(name, data)
    return output.getvalue()


class BatchUploadTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ledger_sheets, cls.filed_sheets, cls.returns = {}, {}, []
        balances = {}
        for index, period in enumerate(PERIODS):
            accounts, declarations = _quarter(index, period, balances)
            cls.ledger_sheets[period] = [
                LEDGER_COLUMNS[1:], *[[record[key] for key in LEDGER_COLUMNS[1:]] for record in accounts],
            ]
            if period != HOLDOUT_PERIOD:
                for tax_sheet, entries in declarations.items():
                    cls.returns.extend(entries)
                    cls.filed_sheets[f"{tax_sheet}_{period}"] = [
                        RETURN_COLUMNS[1:], *[[record[key] for key in RETURN_COLUMNS[1:]] for record in entries],
                    ]
        cls.history_ledgers = _workbook({period: cls.ledger_sheets[period] for period in reversed(TRAINING_PERIODS)})
        cls.history_filings = _workbook(cls.filed_sheets)
        cls.holdout = _workbook({HOLDOUT_PERIOD: cls.ledger_sheets[HOLDOUT_PERIOD]})
        cls.ledger_json = json.dumps([
            {"期间": period, **dict(zip(LEDGER_COLUMNS[1:], row))}
            for period in TRAINING_PERIODS for row in cls.ledger_sheets[period][1:]
        ], ensure_ascii=False, default=str).encode("utf-8")
        cls.filed_json = json.dumps(cls.returns, ensure_ascii=False, default=str).encode("utf-8")
        cls.ledger_zip = _zip([(f"历史/{period}.xlsx", _workbook({"余额表": cls.ledger_sheets[period]}))
                               for period in reversed(TRAINING_PERIODS)])
        cls.filed_zip = _zip([(f"各税种/{title}.xlsx", _workbook({title: rows}))
                              for title, rows in cls.filed_sheets.items()])
        cls.holdout_zip = _zip([(f"{HOLDOUT_PERIOD}.xlsx", cls.holdout)])
        cls.history_members = [("会计/原始导出.xlsx", cls.history_ledgers),
                               ("历次申报/原始导出.xlsx", cls.history_filings)]
        cls.history_bundle = _zip(cls.history_members)
        balance_sheet = _workbook({"报表": [["资产负债表"], ["项目", "期末余额"], ["流动资产", 12000], ["流动负债", 5000]]})
        cash_flow = ("现金流量表\n项目,本期金额\n经营活动产生的现金流量,8000\n投资活动产生的现金流量,300\n")
        digital = (Path(__file__).with_name("fixtures") / "auxiliary_financial_reports.pdf").read_bytes()
        cls.auxiliary_members = [("附表/资产负债表_2026年1月至5月.xlsx", balance_sheet),
                                 ("附表/现金流水汇总.csv", cash_flow.encode("utf-8")),
                                 ("附表/数字报表.pdf", digital)]
        cls.full_history_bundle = _zip([*cls.auxiliary_members, *cls.history_members])
        profit_sheets = {
            f"利润表_{period}": [["利润表"], ["项目", "本期金额", "本年累计金额"],
                               ["营业收入", 100000 + index * 11000, 200000 + index * 15000]]
            for index, period in enumerate(TRAINING_PERIODS)
        }
        profit_statements = _workbook(profit_sheets)
        cls.mixed_sources_bundle = _zip([*cls.auxiliary_members, *cls.history_members,
                                        ("会计/原始利润表.xlsx", profit_statements)])
        current_profit = {f"利润表_{HOLDOUT_PERIOD}": [["利润表"], ["项目", "本季金额"], ["营业收入", 300000]]}
        cls.current_workbook = _workbook({**current_profit, HOLDOUT_PERIOD: cls.ledger_sheets[HOLDOUT_PERIOD]})
        cls.mixed_current_zip = _zip([*cls.auxiliary_members, ("本期财务报表.xlsx", cls.current_workbook)])
        history_balance_sheets = {period: cls.ledger_sheets[period] for period in TRAINING_PERIODS}
        cls.mixed_history_workbook = _workbook(profit_sheets | history_balance_sheets)

    def test_batch_reads_ledger_and_filings_in_period_order(self):
        parsed = parse_ledgers("全年账表.xlsx", self.history_ledgers)
        self.assertEqual(tuple(item.period for item in parsed), TRAINING_PERIODS)
        from_excel = parse_returns("历史申报.xlsx", self.history_filings)
        self.assertEqual(parse_returns("历史申报.json", self.filed_json), from_excel)
        self.assertEqual(tuple(item.period for item in from_excel), TRAINING_PERIODS)
        # Single-period adapters are still used to record an actual filing or compare to one draft.
        with self.assertRaisesRegex(ValueError, "一个月度或季度"):
            parse_return("历史申报.xlsx", self.history_filings)

    def test_zip_reads_multiple_files_and_merges_complementary_tax_forms(self):
        self.assertEqual(parse_ledgers("账表.zip", self.ledger_zip), parse_ledgers("全年账表.xlsx", self.history_ledgers))
        self.assertEqual(parse_returns("税表.zip", self.filed_zip), parse_returns("历史税表.xlsx", self.history_filings))
        split = [(f"各税种/{title}.xlsx", _workbook({title: rows})) for title, rows in self.filed_sheets.items()]
        repeated = _zip([*split, ("副本/申报.xlsx", split[0][1]), ("副本/完整申报.json", self.filed_json)])
        self.assertEqual(parse_returns("税表.zip", repeated), parse_returns("税表.zip", self.filed_zip))

    def test_mixed_archive_deduplicates_complete_exports_and_rejects_changed_amounts(self):
        originals = [("会计/原始导出.xlsx", self.history_ledgers), ("税务/原始导出.xlsx", self.history_filings)]
        ledger_copy = ("会计/导出副本.json", self.ledger_json)
        filed_copy = ("税务/导出副本.json", self.filed_json)
        expected = parse_history_bundle("历史资料.zip", self.history_bundle)
        for members in ([*originals, ledger_copy, filed_copy], [ledger_copy, filed_copy, *originals]):
            self.assertEqual(parse_history_bundle("历史资料.zip", _zip(members)), expected)

        changed_accounts = json.loads(self.ledger_json)
        changed_accounts[0][LEDGER_COLUMNS[-1]] = "99999999.00"
        with self.assertRaisesRegex(ValueError, r"会计/冲突\.json.*科目、金额或期间口径不一致"):
            parse_history_bundle("历史资料.zip", _zip([*originals, (
                "会计/冲突.json", json.dumps(changed_accounts, ensure_ascii=False).encode("utf-8"),
            )]))
        changed_filings = json.loads(self.filed_json)
        changed_filings[0]["申报金额"] = "99999999.00"
        with self.assertRaisesRegex(ValueError, r"税务/冲突\.json.*申报栏位重复"):
            parse_history_bundle("历史资料.zip", _zip([*originals, (
                "税务/冲突.json", json.dumps(changed_filings, ensure_ascii=False).encode("utf-8"),
            )]))

    def test_equivalent_ledger_uploads_preserve_identity_and_reject_conflicting_identity(self):
        period = TRAINING_PERIODS[0]
        columns = [*LEDGER_COLUMNS, TAXPAYER_COLUMN, TAXPAYER_NAME_COLUMN]
        balance = [period, "6001.01", "主营业务收入", 0, 100]
        identity = ["91310000000000001A", "示例公司"]
        unnamed = ("无抬头.xlsx", _workbook({"余额表": [columns, [*balance, None, None]]}))
        named = ("有抬头.xlsx", _workbook({"余额表": [columns, [*balance, *identity]]}))
        for uploads in ([unnamed, named], [named, unnamed]):
            parsed, = parse_ledger_uploads(uploads)
            self.assertEqual(parsed.taxpayer_identity.name, identity[1])
        changed = ("另一企业.xlsx", _workbook({"余额表": [columns, [*balance, "91310000000000001B", identity[1]]]}))
        with self.assertRaisesRegex(ValueError, r"另一企业\.xlsx.*纳税人识别号不一致"):
            parse_ledger_uploads([named, changed])

    def test_mixed_archive_classifies_content_and_reports_the_failing_member(self):
        mixed = _zip([("甲.xlsx", self.history_ledgers), ("乙.json", json.dumps(
            self.returns, ensure_ascii=False, default=str,
        ).encode("utf-8"))])
        ledgers, returns = parse_history_bundle("历史资料.zip", mixed)
        self.assertEqual(ledgers, parse_ledgers("全年账表.xlsx", self.history_ledgers))
        self.assertEqual(returns, parse_returns("历史申报.xlsx", self.history_filings))
        unknown = _workbook({"摘要": [["说明", "示例"]]})
        with self.assertRaisesRegex(ValueError, r"内容/其他\.xlsx.*未识别到"):
            parse_history_bundle("历史资料.zip", _zip([("内容/其他.xlsx", unknown)]))
        with self.assertRaisesRegex(ValueError, "须同时包含"):
            parse_history_bundle("历史资料.zip", self.ledger_zip)
        corrupt = self.returns[0] | {"申报金额": "错误"}
        broken = _zip([("账表.xlsx", self.history_ledgers),
                       ("税务/有误.json", json.dumps([corrupt], ensure_ascii=False).encode("utf-8"))])
        with self.assertRaisesRegex(ValueError, r"税务/有误\.json.*金额"):
            parse_history_bundle("历史资料.zip", broken)

        fixtures = Path(__file__).with_name("fixtures")
        pdfs = _zip([("资料/甲.pdf", (fixtures / "ledger_pdf/history.pdf").read_bytes()),
                     ("资料/乙.pdf", (fixtures / "vat_input_pdf/history.pdf").read_bytes())])
        ledgers, returns = parse_history_bundle("历史资料.zip", pdfs)
        self.assertEqual([item.period for item in ledgers], [item.period for item in returns])
        self.assertEqual(len(ledgers), 4)
        self.assertEqual(returns[0].amounts["vat_special_invoice_input"], 1720)

    def test_batch_uses_primary_reports_and_notices_list_standalone_auxiliary_files(self):
        notices = []
        batch = parse_history_bundle("历史资料.zip", self.full_history_bundle, notice=notices.append)
        self.assertEqual(batch, parse_history_bundle("历史资料.zip", self.history_bundle))
        message, = notices
        for label, _ in self.auxiliary_members:
            self.assertIn(label, message)
        self.assertIn("数字报表.pdf · 现金流量表、资产负债表", message)

        solo = _zip([*self.auxiliary_members, self.history_members[-1]])
        with self.assertRaisesRegex(ValueError, "须同时包含科目余额表或利润表"):
            parse_history_bundle("历史资料.zip", solo)
        lookalike = _workbook({"标签": [["资产负债表"], ["说明", "示例"]]})
        with self.assertRaisesRegex(ValueError, r"假资产负债表\.xlsx.*未识别到"):
            parse_history_bundle("历史资料.zip", _zip([*self.history_members, ("假资产负债表.xlsx", lookalike)]))

    def test_current_financial_uploads_skip_only_recognized_auxiliary_reports(self):
        notices = []
        from_zip = parse_ledgers("本期资料.zip", self.mixed_current_zip, separate_sources=True, notice=notices.append)
        supported = parse_ledger_uploads([("本期财务报表.xlsx", self.current_workbook)], separate_sources=True)
        self.assertEqual(sorted(from_zip, key=lambda item: item.source_kind), supported)
        message, = notices
        for name, _ in self.auxiliary_members:
            self.assertIn(f"本期资料.zip/{name}", message)

        archive = ("财务附表.zip", _zip(self.auxiliary_members))
        standalone = ("现金流量表.csv", self.auxiliary_members[1][1])
        ledger = ("本期财务报表.xlsx", self.current_workbook)
        notices.clear()
        self.assertEqual(parse_ledger_uploads([archive, standalone, ledger], separate_sources=True,
                                              notice=notices.append), supported)
        self.assertIn("现金流量表.csv", notices[0])

        with self.assertRaisesRegex(ValueError, "只有辅助财务报表.*科目余额表或利润表"):
            parse_ledger_uploads([archive, standalone])
        unknown = _workbook({"资料": [["现金流量表"], ["说明", "示例"]]})
        for member in (("未知/说明.xlsx", unknown), ("留出申报/税表.xlsx", self.history_filings),
                       ("损坏/现金流量表.xlsx", b"not a workbook")):
            with self.subTest(member=member[0]), self.assertRaisesRegex(ValueError, member[0]):
                parse_ledgers("本期资料.zip", _zip([ledger, member]), separate_sources=True)

    def test_zip_rejects_invalid_members_without_extraction(self):
        link = ZipInfo("余额表.xlsx")
        link.create_system = 3
        link.external_attr = 0o120777 << 16
        for data, message in (
            (b"invalid", "压缩包.*损坏"),
            (_zip([("../余额表.xlsx", b"")]), "无效的 ZIP 路径"),
            (_zip([("C:/余额表.xlsx", b"")]), "无效的 ZIP 路径"),
            (_zip([(link, b"target")]), "无效的 ZIP 路径或链接"),
            (_zip([("账表.zip", self.ledger_zip)]), "格式不受支持"),
            (_zip([("Table.xlsx", b""), ("table.xlsx", b"")]), "重名报表"),
            (_zip([(".DS_Store", b"entry")]), "未包含可导入报表"),
        ):
            with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                parse_ledgers("档案.zip", data)
        with patch("core.data_io.MAX_ARCHIVE_ENTRIES", 1), self.assertRaisesRegex(ValueError, "超过 1 个条目"):
            parse_ledgers("账表.zip", self.ledger_zip)
        with patch("core.data_io.MAX_FILE_BYTES", 500), self.assertRaisesRegex(ValueError, "账表.xlsx 超过"):
            parse_ledgers("账表.zip", _zip([("账表.xlsx", b"x" * 1000)]))
        with patch("core.data_io.MAX_EXPANDED_BYTES", len(self.holdout)), self.assertRaisesRegex(
            ValueError, "工作簿解压后总大小超过",
        ):
            parse_ledgers("账表.zip", self.holdout_zip)
    def test_multiple_profit_sheets_and_explicit_period_column(self):
        profit = _workbook({
            f"利润表_{period}": [["利润表"], ["项目", "本期金额", "本年累计金额"],
                               ["营业收入", value, value * index]]
            for index, (period, value) in enumerate(zip(TRAINING_PERIODS, (100, 200, 300, 400)), start=1)
        })
        parsed = parse_ledgers("历史利润表.xlsx", profit)
        self.assertTrue(all(item.source_kind == PROFIT_SOURCE and not item.cumulative for item in parsed))
        self.assertEqual([item.revenue() for item in parsed], [100, 200, 300, 400])
        flat = _workbook({"明细": [LEDGER_COLUMNS, *[
            [period, "6001.01", "主营业务收入", 0, amount]
            for period, amount in zip(TRAINING_PERIODS, (110, 220, 330, 440))
        ]]})
        self.assertEqual([item.revenue() for item in parse_ledgers("合并账表.xlsx", flat)], [110, 220, 330, 440])

    def test_shared_workbook_retains_balance_and_profit_at_each_period(self):
        ledgers, returns = parse_history_bundle("历史.zip", _zip([
            ("财务报表.xlsx", self.mixed_history_workbook), ("已申报.xlsx", self.history_filings),
        ]))
        self.assertEqual(len(returns), len(TRAINING_PERIODS))
        for period in TRAINING_PERIODS:
            self.assertEqual({item.source_kind for item in ledgers if item.period == period},
                             {LEDGER_SOURCE, PROFIT_SOURCE})
        retained = parse_ledgers("本期账表.zip", self.mixed_current_zip, separate_sources=True)
        self.assertEqual({item.source_kind: item.period for item in retained},
                         {LEDGER_SOURCE: HOLDOUT_PERIOD, PROFIT_SOURCE: HOLDOUT_PERIOD})
        self.assertEqual(parse_ledger("本期财务报表.xlsx", self.current_workbook).source_kind, LEDGER_SOURCE)

    def test_duplicate_ledger_sheets_and_conflicting_periods_are_explicit(self):
        period = TRAINING_PERIODS[0]
        conflict = _workbook({period: self.ledger_sheets[period],
                              f"重复_{period}": [LEDGER_COLUMNS[1:], ["6051", "其他业务收入", 0, 100]]})
        with self.assertRaisesRegex(ValueError, "多个余额表"):
            parse_ledgers("两份余额.xlsx", conflict)
        conflict = _workbook({period: [LEDGER_COLUMNS, ["2025Q2", "6001.01", "主营业务收入", 0, 100]]})
        with self.assertRaisesRegex(ValueError, "期间缺失或冲突"):
            parse_ledgers("合并账表.xlsx", conflict)
        with self.assertRaisesRegex(ValueError, "多个余额表"):
            parse_ledger("全年账表.xlsx", self.history_ledgers)

    def test_multiple_native_stamp_main_sheets_preserve_layouts(self):
        data = _workbook({
            f"财产和行为税纳税申报表_2025Q{quarter}": [
                ["财产和行为税纳税申报表"], ["税种", "税目", "计税依据", "应纳税额"],
                ["印花税", "买卖合同", 100000 * quarter, 30 * quarter],
            ]
            for quarter in (1, 2)
        })
        parsed = parse_returns("合并财行税申报.xlsx", data)
        self.assertEqual([(row.period, row.amounts["stamp_goods_due"]) for row in parsed], [("2025Q1", 30), ("2025Q2", 60)])
        self.assertTrue(all(row.source_layouts == {STAMP_MAIN} for row in parsed))

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_compiles_equivalent_copies_then_accepts_only_current_ledger(self):
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"):
            key = workspace_key("默认企业")
            app = AppTest.from_file(str(ROOT / "dev_console.py")).run()
            app.radio(key=f"mode_{key}").set_value("离线数学匹配")
            app.file_uploader(key=f"history_ledgers_{key}").set_value([
                ("全年账表.xlsx", self.history_ledgers, XLSX_MIME), ("账表副本.json", self.ledger_json, "application/json"),
            ])
            app.file_uploader(key=f"history_returns_{key}").set_value([
                ("历史申报.xlsx", self.history_filings, XLSX_MIME), ("申报副本.json", self.filed_json, "application/json"),
            ])
            next(item for item in app.button if item.label == "编译企业专属税务规则").click().run()
            self.assertFalse(app.exception)
            self.assertTrue((Path(directory) / "dev-workspaces" / key / "rules.json").exists())

            fresh = AppTest.from_file(str(ROOT / "dev_console.py")).run()
            self.assertFalse(fresh.file_uploader(key=f"history_returns_{key}").value)
            fresh.file_uploader(key=f"current_ledger_{key}").set_value([
                ("本期账表.xlsx", self.holdout, XLSX_MIME), ("本期账表副本.zip", self.holdout_zip, ZIP_MIME),
            ]).run()
            self.assertFalse(fresh.exception)
            draft = fresh.session_state.draft.drafts[0].draft
            self.assertEqual(draft.period, HOLDOUT_PERIOD)
            self.assertTrue(any(alert.code == "NEW_ACCOUNT" and RIGHTS_CODE in alert.message for alert in draft.alerts))

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_streamlit_uses_history_zip_and_reopens_with_current_zip_only(self):
        with TemporaryDirectory() as directory, patch("core.workspace.WORKSPACE_ROOT", Path(directory) / "workspaces"):
            key = workspace_key("默认企业")
            app = AppTest.from_file(str(ROOT / "dev_console.py")).run()
            app.radio(key=f"mode_{key}").set_value("离线数学匹配")
            app.file_uploader(key=f"history_bundle_{key}").set_value(("历史资料.zip", self.mixed_sources_bundle, ZIP_MIME))
            next(item for item in app.button if item.label == "编译企业专属税务规则").click().run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertTrue(any("现金流水汇总.csv" in item.value for item in app.text))
            self.assertTrue(any("科目余额表" in item.value and "4 期训练资料" in item.value for item in app.caption))
            fresh = AppTest.from_file(str(ROOT / "dev_console.py")).run()
            self.assertFalse(fresh.file_uploader(key=f"history_bundle_{key}").value)
            self.assertFalse(fresh.file_uploader(key=f"history_ledgers_{key}").value)
            fresh.file_uploader(key=f"current_ledger_{key}").set_value([("本期账表.zip", self.mixed_current_zip, ZIP_MIME)]).run()
            self.assertFalse(fresh.exception)
            self.assertFalse(fresh.warning)
            self.assertTrue(any("现金流水汇总.csv" in item.value for item in fresh.text))
            fresh.run()
            self.assertTrue(any("现金流水汇总.csv" in item.value for item in fresh.text))
            draft = fresh.session_state.draft.drafts[0].draft
            self.assertEqual(draft.period, HOLDOUT_PERIOD)
            self.assertEqual(next(line.amount for line in draft.lines if line.field == "vat_due"), 130176)
            self.assertTrue(any(alert.code == "NEW_ACCOUNT" and RIGHTS_CODE in alert.message for alert in draft.alerts))

    def test_command_line_compiles_batched_history_and_exports_new_period(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            paths = [root / filename for filename in ("历史资料.zip", "账表本期.zip")]
            for path, data in zip(paths, (self.mixed_sources_bundle, self.mixed_current_zip)):
                path.write_bytes(data)
            compiled = root / "rules.json"
            for args in (
                ("compile", "--offline", "--bundle", paths[0]),
                ("execute", "--ledger", paths[1], "--output-dir", root),
            ):
                result = subprocess.run([sys.executable, "-X", "utf8", "cli.py", *args, "--rules", compiled],
                                        cwd=ROOT, capture_output=True, encoding="utf-8", timeout=30)
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertIn("现金流水汇总.csv", result.stderr)
                if args[0] == "compile":
                    self.assertIn("训练资料 · 科目余额表", result.stdout)
            self.assertEqual(json.loads(compiled.read_bytes())["ledger_source"], LEDGER_SOURCE)
            draft = json.loads((root / f"{HOLDOUT_PERIOD}_draft.json").read_text(encoding="utf-8"))
            self.assertEqual(next(line["amount"] for line in draft["lines"] if line["field"] == "vat_due"), "130176.00")
