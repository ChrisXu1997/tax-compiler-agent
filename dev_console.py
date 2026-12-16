# 旧版工具仅供离线回归和开发使用，不对外暴露。
"""Streamlit interface for local tax rule compilation and review."""

from decimal import Decimal
from io import BytesIO
from hashlib import sha256
import json
from zipfile import ZIP_DEFLATED, ZipFile

import pandas as pd
import streamlit as st

from core.autopilot import Generation, generate, save_feedback
from core.cumulative_cache import remember_cumulative
from core.data_io import (
    REPORT_SUFFIXES, parse_history_bundle, parse_ledger, parse_ledger_uploads, parse_return, parse_return_uploads,
    parse_returns, read_path,
)
from core.draft_export import draft_xlsx
from core.filed_carry_store import load_filed_carry, save_filed_carry
from core.filing_verify import RunComparison, compare_filed, compare_run, comparison_xlsx, compile_blind_rules, split_filed
from core.filing_workflow import FilingDraft, FilingRun, Rules, compile_company_rules, execute_company, validate_input_taxpayer
from core.monthly_cache import remember_months
from core.profit_cache import remember_profit
from core.review_notes import ReviewNotes
from core.rule_compiler import model_configured
from core.schema import GENERAL_MAIN_LAYOUTS, LEDGER_SOURCE, MAX_HISTORY, MIN_HISTORY
from core.tax_executor import render_workpaper
from core.workspace import (
    WORKSPACE_ROOT as PRODUCTION_ROOT, dump_rulebook, load_workspace_rulebook, parse_rulebook,
    save_workspace_rulebook, workspace_key,
)
from mock_data_generator import (
    HOLDOUT_PERIOD, TRAINING_PERIODS, automatic_example, generate_mock_data, ledger_path, return_path,
)

# 旧版企业规则、记忆、期间缓存及仿真文件都保存在独立的开发目录。
WORKSPACE_ROOT = PRODUCTION_ROOT.with_name('dev-workspaces')
DEFAULT_MOCK_DIR = WORKSPACE_ROOT / 'mock'

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TABLE_EXTENSIONS = [suffix.removeprefix(".") for suffix in REPORT_SUFFIXES]
BATCH_EXTENSIONS = [*TABLE_EXTENSIONS, "zip"]
FILED_CARRY_NAME = "filed-vat-carry.json"


def _mock_zip(files) -> bytes:
    buffer = BytesIO()
    with ZipFile(buffer, "w", compression=ZIP_DEFLATED) as archive:
        for path in files:
            archive.write(path, path.name)
    return buffer.getvalue()


def _clear_draft() -> None:
    st.session_state.pop("draft", None)
    st.session_state.pop("draft_request", None)
    st.session_state.pop("draft_auxiliary", None)


def _set_mock_rules(rules: Rules) -> None:
    st.session_state.mock_rules = rules
    _clear_draft()


def _history(mock: bool, ledger_uploads, return_uploads, bundle):
    if mock:
        ledger_files = [ledger_path(DEFAULT_MOCK_DIR, period) for period in TRAINING_PERIODS]
        return_files = [return_path(DEFAULT_MOCK_DIR, period) for period in TRAINING_PERIODS]
        return ([parse_ledger(path.name, read_path(path)) for path in ledger_files],
                [parse_return(path.name, read_path(path)) for path in return_files])
    if bundle is not None:
        if ledger_uploads or return_uploads:
            raise ValueError("请选择上传整包历史资料，或分别上传历史账表和申报表。")
        return parse_history_bundle(bundle.name, bundle.getvalue(), notice=st.text)
    return (parse_ledger_uploads(((file.name, file.getvalue()) for file in ledger_uploads),
                                 separate_sources=True, notice=st.text),
            parse_return_uploads((file.name, file.getvalue()) for file in return_uploads))


def _mock_current_ledger():
    path = ledger_path(DEFAULT_MOCK_DIR, HOLDOUT_PERIOD)
    return parse_ledger(path.name, read_path(path))


def _show_draft(item: FilingDraft, workspace: str | None, *, filed_closing: Decimal | None = None,
                automatic: Generation | None = None) -> None:
    draft, ruleset = item.draft, item.rules
    scope = workspace or "mock"
    if automatic:
        scope = 'auto_' + scope
    taxes = "、".join(draft.tax_burden)
    file_stem = f"{draft.period}_{'_'.join(draft.tax_burden)}"
    st.subheader(f"{draft.period} · {taxes}")
    for alert in draft.alerts:
        if alert.level == "risk":
            st.error(alert.message)
        else:
            st.info(alert.message)
    st.caption(f"{draft.review_status} · 本期收入净额 {draft.revenue:,.2f} 元 · 报送前请专业人员复核")
    if draft.review_findings:
        with st.expander(f'跨期变动与未覆盖科目 · {len(draft.review_findings)} 项'):
            st.caption('未覆盖表示规则没有直接引用该科目，仍需核对其是否与申报有关。')
            for finding in draft.review_findings:
                st.text(finding.message)
    st.caption(f"账表来源期间 · {'、'.join(draft.ledger_periods)}")
    st.dataframe(pd.DataFrame([
        {"税种": line.tax, "栏位": line.label,
         "金额（元）": f"{line.amount:,.2f}" if line.amount is not None else "待补核",
         "复核分级": line.review_status, "状态": line.status}
        for line in draft.lines if not line.audit
    ]), hide_index=True)
    burden_rows = []
    for tax, ratio in draft.tax_burden.items():
        baseline = ruleset.historical_tax_burden[tax]
        burden_rows.append({
            "税种": tax,
            "本期税负率": f"{ratio:.4%}" if ratio is not None else "待补核",
            "历史均值": "无可用基线" if baseline is None else f"{baseline:.4%}",
        })
    st.dataframe(pd.DataFrame(burden_rows), hide_index=True)
    with st.expander("计算溯源与账载复核"):
        for line in draft.lines:
            st.text(line.label)
            if line.formula:
                st.code(line.formula, language="text")
            if line.confidence is not None:
                st.caption(f"审计置信度 {line.confidence:.0%}")
            if line.tax_rate is not None:
                st.caption(f"历史拟合税率 {line.tax_rate.normalize():f}")
            st.text(line.explanation)
            for source in line.sources:
                amount = f"{source.amount:,.2f} 元" if source.amount is not None else "缺失"
                st.text(f"{source.ref} · {source.label} · {amount}")
            for candidate in line.candidates:
                amount = f"{candidate.amount:,.2f} 元" if candidate.amount is not None else "待补核"
                st.text(f"候选复算 · {candidate.formula} · {amount}")
            if line.audit and line.amount is not None:
                st.text(f"账载复核金额 {line.amount:,.2f} 元")
    st.download_button("下载 Markdown 复核底稿", render_workpaper(draft, ruleset),
                       file_name=f"{file_stem}_review.md", mime="text/markdown", key=f"review_{scope}_{file_stem}")
    st.download_button("下载 Excel 申报草稿", draft_xlsx(draft, ruleset.source_layouts),
                       file_name=f"{file_stem}_draft.xlsx", key=f"excel_{scope}_{file_stem}",
                       mime=XLSX_MIME, help="从已识别的正式表式编译后，工作簿可提供主表预填页。")
    editable = {line.field: line for line in draft.lines if not line.audit}
    if editable:
        with st.expander('记录人工复核意见'):
            if automatic:
                st.caption('仅当期的意见保留在本机。长期建议的原因用于后续检索。金额须以正式申报表为准。')
            else:
                st.caption('记录只供复核。下载后可在下次编译时作为历史笔记导入。仅长期建议中的原因参与检索，请勿填写敏感信息。')
            prefix = f'correction_{scope}_{file_stem}_{draft.rule_digest}'
            selected = st.selectbox('修改栏位', list(editable), format_func=lambda k: editable[k].label, key=prefix)
            line = editable[selected]
            entry = f'{prefix}_{selected}_{line.amount}'
            revised = st.text_input('复核金额（元）', key=entry + '_value')
            reason = st.text_input('修改原因', key=entry + '_reason', max_chars=120)
            duration = st.radio('适用范围', ['仅当期', '长期建议'], horizontal=True, key=entry + '_scope')
            if revised and reason:
                try:
                    memo = ReviewNotes.correction(draft.period, selected, line.amount, revised, reason, duration)
                    st.download_button('下载复核记录', memo, f'{file_stem}_{selected}.md', 'text/markdown',
                                       key=entry + '_save')
                    if automatic and workspace and st.button('保存到本地复核记录', key=entry + '_remember'):
                        save_feedback(WORKSPACE_ROOT / workspace, automatic.revision, draft.period,
                                      line, revised, reason, duration)
                        st.session_state['saved_' + workspace] = True
                        st.rerun()
                except (OSError, ValueError) as exc:
                    st.warning(str(exc))
    if automatic:
        return
    with st.expander(f"{draft.period} · 对照已申报税表"):
        uploads = st.file_uploader(
            "同期已申报税表", type=BATCH_EXTENSIONS, accept_multiple_files=True,
            key=f"compare_{scope}_{file_stem}",
            help="可上传多期申报文件。系统选取本份草稿对应的所属期和税种。",
        )
        if uploads:
            try:
                declarations = [form for file in uploads for form in parse_returns(file.name, file.getvalue())]
                tax_scope = set(draft.tax_burden)
                selected = [scoped for form in declarations if form.period == draft.period
                            if (scoped := split_filed(form, tax_scope)) is not None]
                if not selected:
                    raise ValueError(f"上传资料中没有与 {draft.period} · {taxes} 匹配的已申报表。")
                comparison = compare_filed(draft, selected)
            except (OSError, ValueError) as exc:
                st.error(str(exc))
            else:
                if sum(len(form.amounts) for form in selected) < sum(len(form.amounts) for form in declarations):
                    st.caption("已按本份草稿的所属期和税种筛选，上传文件中的其他申报栏位未纳入本份对照。")
                if comparison.passed:
                    st.success("本份草稿的实报逐栏对照通过。")
                else:
                    st.warning("存在金额差异、缺项或风险预警，请核对明细。")
                st.caption(" · ".join(f"{status} {count} 栏" for status, count in comparison.counts.items()))
                st.dataframe(pd.DataFrame([
                    {"税种": row.tax, "栏位": row.label, "草稿（元）": _formatted(row.draft),
                     "已申报（元）": _formatted(row.filed), "差额（元）": _formatted(row.delta), "结果": row.status}
                    for row in comparison.rows
                ]), hide_index=True)
                st.download_button("下载申报对照报告", comparison_xlsx(comparison),
                                   file_name=f"{file_stem}_comparison.xlsx",
                                   key=f"comparison_excel_{file_stem}", mime=XLSX_MIME)
                if workspace is not None and ruleset.vat_filed_closing is not None:
                    main_form = next((form for form in selected if form.source_layouts & GENERAL_MAIN_LAYOUTS), None)
                    if main_form is not None:
                        if filed_closing is not None:
                            st.success(f"本期已登记期末留抵 {filed_closing:,.2f} 元。")
                        if st.button("登记本期已申报留抵", key=f"carry_from_comparison_{scope}_{file_stem}",
                                     help="保存这份已申报主表通过核验的期末留抵，供下期计算。"):
                            try:
                                save_filed_carry(WORKSPACE_ROOT / workspace / FILED_CARRY_NAME, ruleset, main_form)
                            except (OSError, ValueError) as exc:
                                st.error(str(exc))
                            else:
                                st.rerun()


def _formatted(value) -> str:
    return f"{value:,.2f}" if value is not None else ""


def _rules_for_workspace(mock: bool, key: str | None) -> Rules:
    if mock:
        return st.session_state.get("mock_rules", ())
    if key is not None:
        try:
            return load_workspace_rulebook(WORKSPACE_ROOT, key) or ()
        except (ValueError, OSError) as exc:
            st.error(str(exc))
    return ()


def _store_rules(rules: Rules, mock: bool, key: str | None) -> Rules:
    if mock:
        _set_mock_rules(rules)
    elif key is not None:
        rules = save_workspace_rulebook(WORKSPACE_ROOT, key, rules)
        _clear_draft()
    return rules


def _filed_balances(rules: Rules, workspace: str) -> dict[str, Decimal]:
    rule = next((rule for rule in rules if rule.vat_filed_closing is not None), None)
    if rule is None:
        return {}
    path = WORKSPACE_ROOT / workspace / FILED_CARRY_NAME
    with st.expander("登记已申报增值税留抵"):
        st.caption("可在草稿的实报对照里登记，也可在此补录已申报主表。下期上传账表时自动带入已登记的期末留抵。")
        uploaded = st.file_uploader("已申报增值税主表", type=TABLE_EXTENSIONS,
                                    key=f"filed_carry_{workspace}")
        if st.button("保存已申报留抵", key=f"save_filed_carry_{workspace}", disabled=uploaded is None):
            try:
                form = parse_return(uploaded.name, uploaded.getvalue())
                item = save_filed_carry(path, rule, form)
            except (OSError, ValueError) as exc:
                st.error(str(exc))
            else:
                st.success(f"已保存 {item.period} 期末留抵 {item.closing:,.2f} 元。")
        try:
            history = load_filed_carry(path, rule)
        except (OSError, ValueError) as exc:
            st.warning(f"本地已申报留抵无法读取。{exc}")
            return {}
        if history.notice:
            st.warning(history.notice)
        if history.newest is not None:
            st.caption(f"最新已登记 · {history.newest.period} · {history.newest.closing:,.2f} 元")
    return history.balances


def _calculate_uploaded_drafts(rules: Rules, uploads, workspace: str, filed_balances: dict[str, Decimal]) -> None:
    files = [(upload.name, upload.getvalue()) for upload in uploads]
    request = (tuple(rule.model_dump_json() for rule in rules),
               tuple(sorted((name, sha256(data).digest()) for name, data in files)),
               tuple(sorted(filed_balances.items())))
    if st.session_state.get("draft_request") != request:
        _clear_draft()
        auxiliary = []
        ledgers = parse_ledger_uploads(files, separate_sources=True, notice=auxiliary.append)
        taxpayer = validate_input_taxpayer(ledgers, rules)
        root = WORKSPACE_ROOT / workspace
        if taxpayer is not None:
            root = root / "financial-cache" / taxpayer
        try:
            supporting = remember_months(root / "monthly-ledgers.json", ledgers, rules, taxpayer=taxpayer)
        except (OSError, ValueError) as exc:
            st.warning(f"本地月账复用暂不可用。{exc}")
            supporting = ()
        try:
            supporting_profit = remember_profit(root / "profit-revenue.json", ledgers, rules, taxpayer=taxpayer)
        except (OSError, ValueError) as exc:
            st.warning(f"本地利润表复用暂不可用。{exc}")
            supporting_profit = ()
        supporting_cumulative = ()
        if any(rule.ledger_source == LEDGER_SOURCE for rule in rules):
            try:
                supporting_cumulative = remember_cumulative(root / "cumulative-ledgers.json", ledgers, taxpayer=taxpayer)
            except (OSError, ValueError) as exc:
                st.warning(f"本地累计余额表复用暂不可用。{exc}")
        st.session_state.draft = execute_company(
            ledgers, rules, supporting_months=supporting, supporting_profit=supporting_profit,
            filed_balances=filed_balances, supporting_cumulative=supporting_cumulative,
        )
        st.session_state.draft_auxiliary = auxiliary
        st.session_state.draft_request = request


def _blind_archive(rulebook: str, run: FilingRun, report: RunComparison) -> bytes:
    buffer = BytesIO()
    with ZipFile(buffer, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("rules.json", rulebook)
        status = "通过" if report.passed else "待复核"
        summary = [f"独立盲测 · {status}", *report.notices]
        for item in run.drafts:
            draft = item.draft
            stem = f"{draft.period}_{'_'.join(draft.tax_burden)}"
            archive.writestr(f"{stem}_draft.xlsx", draft_xlsx(draft, item.rules.source_layouts))
            archive.writestr(f"{stem}_review.md", render_workpaper(draft, item.rules))
        for draft, comparison in report.comparisons:
            stem = f"{draft.period}_{'_'.join(draft.tax_burden)}"
            summary.append(stem + " · " + "、".join(f"{label} {count} 栏" for label, count in comparison.counts.items()))
            archive.writestr(f"{stem}_comparison.xlsx", comparison_xlsx(comparison))
        archive.writestr("验收摘要.txt", "\n".join(summary) + "\n")
    return buffer.getvalue()


def _show_blind_test() -> None:
    with st.expander("独立盲测"):
        st.caption("从历史资料重新编译，用留出账表生成草稿，再与留出申报表逐栏对照。")
        with st.form("blind_test"):
            history = st.file_uploader("盲测训练资料 ZIP", type=["zip"], key="blind_history")
            current = st.file_uploader("留出期财务账表", type=BATCH_EXTENSIONS, accept_multiple_files=True,
                                       key="blind_ledger")
            filed = st.file_uploader("留出期已申报税表", type=BATCH_EXTENSIONS, accept_multiple_files=True,
                                     key="blind_filed")
            use_model = st.checkbox("模型语义编译（发送候选公式、科目名称和回测误差）",
                                    disabled=not model_configured(), key="blind_model")
            submitted = st.form_submit_button("运行独立盲测")
        if submitted:
            st.session_state.pop("blind_result", None)
            try:
                if history is None or not current or not filed:
                    raise ValueError("请上传训练资料 ZIP、留出期财务账表和留出期已申报税表。")
                with st.spinner("正在生成留出期草稿并对照实报…"):
                    historical, declarations = parse_history_bundle(history.name, history.getvalue(), notice=st.text)
                    ledgers = parse_ledger_uploads(((file.name, file.getvalue()) for file in current),
                                                   separate_sources=True, notice=st.text)
                    rules = compile_blind_rules(historical, declarations, ledgers, offline=not use_model)
                    rulebook = dump_rulebook(rules)
                    run = execute_company(ledgers, parse_rulebook(rulebook.encode("utf-8")))
                    if not run.drafts:
                        raise ValueError("无法从留出账表生成草稿。" + " ".join(run.notices))
                    actual = parse_return_uploads((file.name, file.getvalue()) for file in filed)
                    report = compare_run(run, actual)
                    st.session_state.blind_result = report, _blind_archive(rulebook, run, report)
            except (OSError, ValueError) as exc:
                st.error(str(exc))
        if result := st.session_state.get("blind_result"):
            report, archive = result
            if report.passed:
                st.success("独立盲测通过")
            else:
                st.warning("独立盲测待复核。请查看差异、缺项和风险预警。")
            for draft, comparison in report.comparisons:
                scope = f"{draft.period} · {'、'.join(draft.tax_burden)}"
                st.text(scope + " · " + "、".join(f"{status} {count} 栏" for status, count in comparison.counts.items()))
            for notice in report.notices:
                st.text(notice)
            st.download_button("下载盲测规则、草稿及对照报告", archive,
                               file_name="tax-compiler-blind-test.zip", mime="application/zip")


def _queue_import(widget: str) -> None:
    uploads = st.session_state.get(widget, [])
    st.session_state[widget + '_pending'] = [(f.name, f.getvalue()) for f in uploads]
    st.session_state.pop(widget, None)


def _all_reports(result: Generation) -> bytes:
    buffer = BytesIO()
    with ZipFile(buffer, 'w', compression=ZIP_DEFLATED) as archive:
        for item in result.run.drafts:
            draft = item.draft
            stem = f"{draft.period}_{'_'.join(draft.tax_burden)}"
            archive.writestr(stem + '_draft.xlsx', draft_xlsx(draft, item.rules.source_layouts))
            archive.writestr(stem + '_review.md', render_workpaper(draft, item.rules))
        for name, data in result.custom.items():
            archive.writestr(name, data)
        if result.run.notices:
            archive.writestr('复核提醒.txt', '\n'.join(result.run.notices))
    return buffer.getvalue()


def _automatic(key: str) -> None:
    home = WORKSPACE_ROOT / key
    widget = 'auto_' + key
    st.header('导入资料，自动生成税表')
    st.write('首次导入至少 4 期已申报税表、同期账表和本期账表。以后只需补充新资料，可随时加入会计习惯。')
    st.caption('自动模式离线计算。资料保存在本机，历史税表视为已申报，请勿导入草稿。')
    st.file_uploader('账表、已申报税表、会计笔记或 ZIP', type=[*BATCH_EXTENSIONS, 'md', 'txt'],
                     accept_multiple_files=True, key=widget, on_change=_queue_import, args=(widget,))
    with st.expander('查看导入格式和示例'):
        st.write('账表可用科目余额表或利润表。标准税表支持增值税、印花税的已适配表式。PDF 需要文字层。')
        st.write('会计习惯用 UTF-8 的 TXT 或 Markdown，每行一条。建议注明栏位全名和科目编码。')
        st.code('服务等销售额 取科目 6001.02\n买卖合同计税依据 核对当期采购合同', language='text')
        st.write('其他税种可按样例的五列顺序使用单工作表 Excel 或 UTF-8 CSV，每个栏位每期一行，配套单期科目余额表。')
        st.caption('试用请先切换到单独的空白工作区，再把下面的仿真包直接拖入上传框。不要和正式账表混用。')
        st.download_button('下载自动出表仿真包', automatic_example(), 'auto-example.zip', 'application/zip')
        sample = '期间,税种,栏位编码,栏位名称,申报金额\n' + ''.join(
            f'2025Q{i},房产税,001,应纳房产税,{v}.00\n' for i, v in enumerate([1200, 1300, 1100, 1450], 1))
        st.download_button('下载通用税表样例', sample.encode('utf-8-sig'), 'history.tax.csv', 'text/csv')
    files = st.session_state.pop(widget + '_pending', [])
    if not files and not (home / 'memory.json').exists():
        return
    try:
        with st.spinner('正在核对企业、配对期间并回测规则…'):
            result = generate(home, files)
    except (OSError, ValueError) as exc:
        st.error(f'自动出表未完成，未覆盖已有资料。{exc}')
        return
    if st.session_state.pop('saved_' + key, False):
        st.success('复核记录已保存在本机。')
    books, returns, notes = result.counts
    st.caption(f'本地历史 · {books} 份账表 · {returns} 期标准税表 · {notes} 份笔记 · {len(result.feedback)} 条复核记录')
    for group in result.rules:
        taxes = '、'.join(group.historical_tax_burden)
        st.text(f'{taxes} · 已学习 {group.periods[0]} 至 {group.periods[-1]} · {len(group.rules)} 条已回测规则')
    if result.feedback or result.notes.lines:
        with st.expander('查看本地会计笔记和复核记录'):
            for ref, line in result.notes.lines:
                st.text(f'{ref}  {line}')
            for memo in result.feedback:
                st.text(memo)
    for notice in result.run.notices:
        st.warning(notice)
    if result.run.drafts or result.custom:
        st.download_button('下载全部草稿与复核资料', _all_reports(result), 'tax-drafts.zip', 'application/zip',
                           type='primary')
    for name, data in result.custom.items():
        st.subheader(f'{name[7:-5]} · 通用税表草稿')
        st.download_button('下载通用税表和逐期回测', data, name, XLSX_MIME, key=widget + name)
    for item in result.run.drafts:
        _show_draft(item, key, automatic=result)


def main() -> None:
    st.set_page_config(page_title="TaxCompiler-Agent", layout="wide")
    st.title("TaxCompiler-Agent")
    st.caption("编译企业历史税务规则 · 生成本地申报草稿与复核底稿")
    if st.button("生成仿真测试数据"):
        try:
            st.session_state.mock_zip = _mock_zip(generate_mock_data(DEFAULT_MOCK_DIR))
            st.session_state.use_mock = True
            _set_mock_rules(())
        except (OSError, ValueError) as exc:
            st.error(str(exc))
    if data := st.session_state.get("mock_zip"):
        st.download_button("下载五期 Excel / JSON 仿真账表", data,
                           file_name="tax-compiler-mock.zip", mime="application/zip")
    mock = st.checkbox("使用本地仿真账表", key="use_mock", on_change=_clear_draft)
    key = None
    if mock:
        st.caption(f"历史编译使用 {'、'.join(TRAINING_PERIODS)}，新一期使用 {HOLDOUT_PERIOD}。")
    else:
        name = st.text_input("企业工作区", value="默认企业", on_change=_clear_draft,
                             help="同一企业以后继续使用这个名称。仿真规则存放在独立会话中。")
        try:
            key = workspace_key(name)
        except ValueError as exc:
            st.error(str(exc))
    widget_scope = "mock" if mock else key or "invalid"
    rules = _rules_for_workspace(mock, key)

    if key is not None:
        auto_tab, advanced = st.tabs(['自动出表', '手动编译与独立盲测'])
        with auto_tab:
            _automatic(key)
    else:
        advanced = st.container()
    left, right = advanced.columns(2)
    with left:
        st.header("编译企业专属税务规则")
        st.caption(f"每个税种至少导入 {MIN_HISTORY} 期历史申报表和对应账表，训练采用最近最多 {MAX_HISTORY} 期。"
                   "按月、按季申报的税种可一起上传。")
        ledger_uploads = st.file_uploader(
            "历史科目余额表或利润表", type=BATCH_EXTENSIONS, accept_multiple_files=True, disabled=mock,
            key=f"history_ledgers_{widget_scope}",
            help="可直接上传账表 ZIP。余额表请保留人民币口径及金额单位，含辅助明细时请保留科目合计。",
        )
        return_uploads = st.file_uploader("历史纳税申报表", type=BATCH_EXTENSIONS,
                                         accept_multiple_files=True, disabled=mock,
                                         key=f"history_returns_{widget_scope}",
                                         help="可上传多期申报表或只含申报表的 ZIP。PDF 须有文字层。")
        with st.expander("一次上传历史账表和申报表"):
            bundle = st.file_uploader("历史资料包", type=["zip"], disabled=mock,
                                      key=f"history_bundle_{widget_scope}",
                                      help="同一 ZIP 可混放历史账表和已申报税表。识别出的资产负债表和现金流量表仅供参考。")
        mode = st.radio("编译方式", ("离线数学匹配", "模型语义编译"),
                        index=int(not mock and model_configured()), horizontal=True, key=f"mode_{widget_scope}")
        if mode == "模型语义编译":
            st.caption('模型会接收候选公式、来源科目、历史期间与回测摘要，以及可核实的旧规则匹配编号。')
        share_notes = False
        with st.expander('历史复核笔记（可选）'):
            uploads = st.file_uploader('同企业的会计说明或复核记录', type=['txt', 'md'], accept_multiple_files=True,
                                       key=f'notes_{widget_scope}')
            st.caption('UTF-8，每行一条，最多 8 份共 128 KiB。默认仅在本地检索。每栏最多引用两行，文件顺序为 D1、D2…')
            if uploads and mode == '模型语义编译':
                version = sha256(''.join(sha256(f.getbuffer()).hexdigest() for f in uploads).encode()).hexdigest()
                share_notes = st.checkbox('允许模型读取本次命中的笔记片段', key=f'share_{widget_scope}_{version}')
                st.caption('命中行会发送到配置的模型服务。请事先删除客户名称、金额等敏感内容。')
        if st.button("编译企业专属税务规则", type="primary", disabled=not (mock or key)):
            try:
                with st.spinner("正在匹配并回放历史规则…"):
                    ledgers, declarations = _history(mock, ledger_uploads, return_uploads, bundle)
                    validate_input_taxpayer((*ledgers, *declarations), rules)
                    notes = ReviewNotes.parse((f.name, f.getvalue()) for f in uploads)
                    compiled = compile_company_rules(ledgers, declarations, offline=mode == "离线数学匹配",
                                                     previous=rules, notes=notes, share_notes=share_notes)
                    if uploads and not any('相关笔记（' in r.explanation for group in compiled for r in group.rules):
                        st.info('本次采纳的规则没有命中笔记。可在笔记行首注明栏位编码或完整栏位名称。')
                    rules = _store_rules(compiled, mock, key)
            except (ValueError, OSError) as exc:
                st.error(str(exc))
        with st.expander("载入已有规则"):
            rule_file = st.file_uploader("rules.json", type=["json"], key=f"rule_upload_{widget_scope}")
            if st.button("载入规则", disabled=rule_file is None or not (mock or key)):
                try:
                    rules = _store_rules(parse_rulebook(rule_file.getvalue()), mock, key)
                except (ValueError, OSError) as exc:
                    st.error(str(exc))
        if rules:
            if not mock:
                st.success("已加载企业规则")
            for ruleset in rules:
                cadence = "月度" if ruleset.periods[-1][4] == "M" else "季度"
                taxes = "、".join(ruleset.historical_tax_burden)
                source = "科目余额表" if ruleset.ledger_source == LEDGER_SOURCE else "利润表"
                st.caption(f"{taxes} · {cadence} · {source} · {len(ruleset.periods)} 期训练资料 · {len(ruleset.rules)} 条规则")
                st.text("训练期间 · " + "、".join(ruleset.periods))
                st.text(f"编译来源 · {ruleset.compiler}")
                if ruleset.unresolved_fields:
                    st.warning("待补栏位 · " + "、".join(ruleset.unresolved_fields))
                if ruleset.historical_unmapped_fields:
                    st.warning("历史资料存在待核对栏位 · " + "、".join(ruleset.historical_unmapped_fields))
            rules_json = dump_rulebook(rules)
            with st.expander("查看 rules.json", expanded=True):
                st.json(json.loads(rules_json), expanded=False)
            st.download_button("下载 rules.json", rules_json, "rules.json", "application/json")
        filed_balances = _filed_balances(rules, key) if key is not None and rules else {}

    with right:
        st.header("生成申报草稿")
        ledger_uploads = st.file_uploader("本期科目余额表或利润表", type=BATCH_EXTENSIONS,
                                          accept_multiple_files=True, disabled=mock or not rules,
                                          key=f"current_ledger_{widget_scope}", on_change=_clear_draft,
                                          help="使用与训练一致的财务资料，保留人民币口径及金额单位。"
                                               "ZIP 可附带资产负债表和现金流量表。"
                                               "近期利润表收入和用于季度合计的月度账表保存在本机。")
        try:
            if mock and st.button("一键生成申报草稿", type="primary", disabled=not rules):
                _clear_draft()
                st.session_state.draft = execute_company([_mock_current_ledger()], rules)
            elif not mock and rules and ledger_uploads and key is not None:
                _calculate_uploaded_drafts(rules, ledger_uploads, key, filed_balances)
        except (ValueError, OSError) as exc:
            st.error(str(exc))
        if not rules:
            st.info("编译或载入企业规则后，即可上传新一期账表。")
        elif run := st.session_state.get("draft"):
            for report in st.session_state.get("draft_auxiliary", ()):
                st.text(report)
            for notice in run.notices:
                st.warning(notice)
            for item in run.drafts:
                _show_draft(item, key, filed_closing=filed_balances.get(item.draft.period))
    with advanced:
        _show_blind_test()


if __name__ == "__main__":
    main()
