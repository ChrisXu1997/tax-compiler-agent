"""Single-enterprise filing workbench. Development and replay tools live separately."""
from dataclasses import replace
from datetime import datetime
from html import escape
from io import BytesIO
import json
import os
from zipfile import ZIP_DEFLATED, ZipFile

import streamlit as st

from core.autopilot import Generation, generate_reviewed, inventory, record_feedback
from core.draft_export import draft_xlsx
from core.model_service import DEFAULT_BASE_URL, ModelService
from core.tax_executor import render_workpaper
from core.workspace import WORKSPACE_ROOT, workspace_key


STYLE = '''<style>
[data-testid="stMainBlockContainer"] {max-width:1220px;padding-top:3.4rem;padding-bottom:4rem}
[data-testid="stHeader"] {background:transparent; height:2.75rem}
.st-key-intake, [class*="st-key-draft_sheet_"] {background:white;border-color:#dce5e9!important;border-radius:12px!important;padding:22px!important}
[data-testid="stFileUploaderDropzone"] {border:1px dashed #8caeae;background:#f2f8f7;border-radius:9px}
[data-testid="stSidebar"] {border-right:1px solid #d7e1e5}
[data-testid="stSidebarUserContent"] {padding-top:0!important}
[data-testid="stSidebarUserContent"] .stVerticalBlock {gap:0.6rem}
[data-testid="stSidebarUserContent"] hr {margin:6px 0}
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p {color:#445f6c!important;line-height:1.6;opacity:1!important}
[data-testid="stFileUploaderDropzone"] button {font-size:0}
[data-testid="stFileUploaderDropzone"] button:after {content:'选择文件';font-size:14px}
[data-testid="stFileUploaderDropzone"] button > div {display:none}
h1 {font-size:1.95rem!important;letter-spacing:.01em;padding-top:0!important}
h2 {font-size:1.17rem!important;letter-spacing:.02em}
h3 {font-size:1.05rem!important}
.brand {display:flex;align-items:center;gap:12px;color:#193b46;font-weight:700;font-size:19px}
.brand:before {content:'税';display:grid;place-items:center;width:38px;height:38px;background:#0b655e;border-radius:10px;color:white}
.brand small,.eyebrow {display:block;font:600 11px/1.8 system-ui;letter-spacing:.14em;color:#40666c}
.stats {display:grid;grid-template-columns:repeat(4,1fr);background:#173b49;color:#fff;border-radius:12px;padding:21px 0;margin:0 0 8px}
.stat {padding:0 24px;border-left:1px solid #46626b}.stat:first-child{border:0}
.stat span {font-size:13px;color:#d4e5e7}.stat b {display:block;font:600 30px/1.4 system-ui;font-variant-numeric:tabular-nums}
.stat em {color:#9cd9cc;font:400 13px system-ui;margin-left:6px}
.pill {display:inline-flex;gap:8px;align-items:center;background:#d8eee7;color:#125e51;border-radius:20px;padding:5px 12px;font-size:13px}
.pill:before {content:'';background:currentColor;width:7px;height:7px;border-radius:50%}
.pill.wait {background:#fff0d4;color:#8c500d}
@media(max-width:700px){.stats{grid-template-columns:1fr 1fr;row-gap:14px}.stat:nth-child(3){border:0}.stat{padding:0 16px}.stat b{font-size:23px}}
</style>'''
BRAND = '''<div class="brand"><div>财税工作台<small>TAX COMPILER</small></div></div>'''


def _connection(company):
    st.html(BRAND)
    st.divider()
    st.text(f'当前企业  ·  {company}')
    st.divider()
    st.subheader('模型服务')
    service = st.session_state.get('active_service')
    if not service:
        try:
            service = ModelService.from_env()
        except ValueError as exc:
            st.html('<span class="pill wait">待配置</span>')
            if 'OPENAI_API_KEY' not in str(exc):
                st.caption(str(exc))
    if service:
        session = 'active_service' in st.session_state
        status = '会话已验证' if session else '部署已配置'
        st.html(f'<span class="pill">{status}</span>')
        st.text(service.model)
        st.caption(service.base_url)
        if session and st.button('清除会话配置', key='forget'):
            st.session_state.pop('active_service', None)
            st.session_state.pop('result', None)
            st.rerun()
        if not session and st.button('验证服务连接', key='verify', help='用合成栏位验证接口，不发送企业资料。'):
            try:
                service.verify()
                st.success('连接及结构化响应正常')
            except ValueError as exc:
                st.error(str(exc))
        return service
    st.caption('填写获准使用的模型服务。验证只发送一个合成栏位，可能产生少量费用。')
    with st.form('connect', clear_on_submit=True):
        url = st.text_input('服务地址', DEFAULT_BASE_URL, key='user_url')
        model = st.text_input('模型名称', key='user_model')
        token = st.text_input('API Key', type='password', key='user_key', autocomplete='off')
        if st.form_submit_button('验证并启用', key='activate', type='primary'):
            try:
                configured = ModelService(token.strip(), model.strip(), url.strip())
                with st.spinner('正在验证模型服务…'):
                    configured.verify()
            except ValueError as exc:
                st.error(str(exc))
            else:
                st.session_state.active_service = configured
                st.rerun()
    st.caption('密钥仅保留在当前会话，长期配置由部署管理员维护。')
    return None


def _mapping_records(result: Generation) -> tuple:
    """本代取数映射：优先 Generation.mappings，旧结构回退 receipt.mappings。"""
    records = getattr(result, 'mappings', None)
    if records is None and result.receipt is not None:
        records = getattr(result.receipt, 'mappings', None)
    return tuple(records or ())


def _trial_records(result: Generation) -> tuple:
    """未验证试算：仅展示核对，不进入草稿与下载。"""
    return tuple(getattr(result, 'trials', None) or ())


def _period_span(periods) -> str:
    if not periods:
        return '—'
    return f'{periods[0]}–{periods[-1]}（{len(periods)}期）'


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
        mappings = _mapping_records(result)
        if mappings:
            archive.writestr('企业取数配置.json', json.dumps(
                {'mappings': [record.model_dump(mode='json') for record in mappings]},
                ensure_ascii=False, indent=2))
        if result.run.notices:
            archive.writestr('复核提醒.txt', '\n'.join(result.run.notices))
        if result.receipt:
            archive.writestr('模型审阅记录.json', result.receipt.model_dump_json(indent=2))
        if result.feedback:
            archive.writestr('人工复核记录.txt', ''.join(result.feedback))
    return buffer.getvalue()


def _summary(summary):
    figures = [('账表记录', summary.counts[0], '份'), ('标准申报', summary.counts[1], '期'),
               ('会计笔记', summary.counts[2], '份'), ('复核记录', summary.feedback_count, '条')]
    st.html('<div class="stats">' + ''.join(
        f'<div class="stat"><span>{label}</span><b>{n}<em>{unit}</em></b></div>'
        for label, n, unit in figures) + '</div>')
    if summary.custom_count:
        st.caption(f'另已归档通用申报明细 {summary.custom_count} 组')


def _submit(home, service, summary):
    epoch = st.session_state.get('epoch', 0)
    with st.container(border=True, key='intake'):
        st.header('申报资料')
        st.caption('提供至少 4 期实报及同期账表，再加本期账表，即可学习企业取数规则。只有科目余额表时，可先单独试算，结果未经实报验证。')
        files = st.file_uploader('选择本企业资料', accept_multiple_files=True, key=f'inbox_{epoch}',
                                 label_visibility='collapsed',
                                 type=['xlsx', 'xls', 'csv', 'tsv', 'json', 'zip', 'pdf', 'txt', 'md'])
        with st.expander('资料要求与支持范围'):
            st.write('账表使用科目余额表或单体利润表。增值税、印花税支持已适配的报表版式。PDF 须有文字层。')
            st.write('其他税种使用 Excel 或 CSV，按顺序提供期间、税种、栏位编码、栏位名称、申报金额，可追加纳税人识别号。')
            st.write('会计习惯请用 UTF-8 文本，每行一条。请先移除个人信息。请勿上传草稿或复核底稿作为已申报数据。')
            st.write('模型按科目名称、层级、借贷方向、栏位与变化趋势提议取数。历史回测不符时可修正一次，复核时还会发送候选公式、历史期间、差额摘要。')
            st.write('例如可在笔记中注明“买卖合同计税依据按采购借方和合同收入贷方分摊”。已知比例可写明，未知比例由本机用实报验证。')
        share = st.checkbox('允许模型读取本次命中的笔记片段', key=f'share_{epoch}',
                            help='片段经过基础遮盖，仍可能包含企业信息。默认仅在本机检索。')
        st.caption('模型会收到科目编码、名称、方向、栏位、趋势、候选公式与回测摘要。原始文件和账表明细金额留在本机。'
                   '笔记片段需单独勾选共享。请先脱敏，生成结果须人工复核。')
        if not service:
            st.warning('请在侧栏配置模型服务，再提交企业资料。')
        label = '导入并生成草稿' if files or not summary.revision else '使用已存资料重新生成'
        if st.button(label, type='primary', key='generate', disabled=not service or not (files or summary.revision)):
            st.session_state.pop('result', None)
            try:
                with st.spinner('正在提取企业取数规则、逐期核对实报并提交模型复核…'):
                    result = generate_reviewed(home, [(f.name, f.getvalue()) for f in files], service,
                                               share_notes=share, expected=summary.revision)
            except ValueError as exc:
                st.error('本次处理已中止，原资料未变更。')
                st.text(str(exc))
            else:
                st.session_state.result = result
                st.session_state.stamp = (datetime.now().strftime('%Y-%m-%d %H:%M'), service.model, share)
                st.session_state.epoch = epoch + 1
                st.rerun()
        if summary.revision and not files:
            st.caption('重新生成将再次请求模型，可能产生费用。查看本页或保存复核记录不会触发请求。')
    return bool(files)


def _feedback(home, result, draft, suffix):
    editable = {line.field: line for line in draft.lines if not line.audit}
    if not editable:
        return
    with st.expander('登记复核意见'):
        st.caption('复核金额作为记录保存，不覆盖草稿。长期建议的原因可用于下次学习。')
        with st.form('feedback_' + suffix, clear_on_submit=True):
            key = st.selectbox('复核栏位', list(editable), format_func=lambda k: f'{editable[k].tax} · {editable[k].label}')
            amount = st.text_input('复核金额（元）')
            reason = st.text_input('修改原因', max_chars=120)
            scope = st.radio('适用范围', ['仅当期', '长期建议'], horizontal=True)
            if st.form_submit_button('保存复核记录'):
                try:
                    revision = record_feedback(home, result.revision, draft.period, editable[key], amount, reason, scope)
                except ValueError as exc:
                    st.error(str(exc))
                else:
                    from core.review_notes import ReviewNotes
                    memo = ReviewNotes.correction(draft.period, key, editable[key].amount, amount, reason, scope)
                    entries = tuple(dict.fromkeys((*result.feedback, memo)))
                    st.session_state.result = replace(result, revision=revision, feedback=entries)
                    st.session_state.saved = True
                    st.rerun()


def _results(home, result):
    when, model, shared = st.session_state.stamp
    mappings = _mapping_records(result)
    trials = _trial_records(result)
    st.header('申报复核')
    if result.reviewed:
        st.caption(f'{when}  ·  {model} 已审阅 {result.reviewed} 个候选栏位  ·  笔记片段共享{"已开启" if shared else "已关闭"}')
    else:
        st.info('资料已保存。本次尚无可提交模型审阅的候选栏位。')
    for message in result.run.notices:
        st.text(message)
    if not result.run.drafts and not result.custom and not mappings and not trials:
        st.info('暂无可生成的草稿。请核对历史完整性，并补充未申报期间的账表。')
        return
    if st.session_state.pop('saved', False):
        st.success('复核意见已保存。草稿金额保持不变。')
    if result.run.drafts or result.custom or mappings:
        st.download_button('下载全部草稿与复核资料', _all_reports(result), '申报复核资料.zip',
                           mime='application/zip', on_click='ignore', type='primary')
    if result.feedback:
        with st.expander('本企业复核记录'):
            st.text(''.join(result.feedback))
    for index, item in enumerate(result.run.drafts):
        draft = item.draft
        with st.container(border=True, key=f'draft_sheet_{index}'):
            st.subheader(f"{draft.period}  ·  {'、'.join(draft.tax_burden)}")
            st.caption(f'{draft.review_status}  ·  收入净额 {draft.revenue:,.2f} 元  ·  历史依据 {item.rules.periods[0]} 至 {item.rules.periods[-1]}')
            for alert in draft.alerts:
                (st.warning if alert.level == 'risk' else st.info)(escape(alert.message))
            if draft.review_findings:
                with st.expander(f'跨期变动及未覆盖科目 · {len(draft.review_findings)} 项'):
                    for finding in draft.review_findings:
                        st.text(finding.message)
            st.dataframe([{'税种': x.tax, '申报栏位': x.label,
                           '草稿金额（元）': f'{x.amount:,.2f}' if x.amount is not None else '待补核',
                           '复核等级': x.review_status, '取数状态': x.status}
                          for x in draft.lines if not x.audit], hide_index=True)
            with st.expander('查看计算依据与模型意见'):
                for line in draft.lines:
                    st.text(f'{line.label}  ·  {line.formula or "未确定公式"}')
                    st.text(line.explanation)
                    for source in line.sources:
                        value = f'{source.amount:,.2f} 元' if source.amount is not None else '缺失'
                        st.text(f'{source.ref} · {source.label} · {value}')
            _feedback(home, result, draft, str(index))
    if mappings:
        with st.expander(f'企业取数配置 · {len(mappings)} 项'):
            st.caption('经历史回测验证的取数公式与科目映射。导出件不含税号与原始金额。')
            st.dataframe([{'税种': m.tax, '申报栏位': m.label, '取数公式': m.formula, '状态': m.status,
                           '回放期间': _period_span(m.periods),
                           '来源科目': '；'.join(f'{ref} {label}' for ref, label in m.sources.items())}
                          for m in mappings], hide_index=True)
            for m in mappings:
                with st.expander(f'取数依据 · {m.label}'):
                    for ref, label in m.sources.items():
                        weight = m.weights.get(ref)
                        st.text(f'{ref}  ·  {label}  ·  权重 {weight if weight is not None else "未加权"}')
                    st.text(m.explanation)
    if result.custom:
        st.subheader('通用税表')
        st.caption('请在工作簿内核对逐期回测结果、模型意见和待补栏位。')
        for name, data in result.custom.items():
            st.download_button('下载 ' + name, data, name, key='custom_' + name, on_click='ignore')
    if trials:
        st.subheader('未验证试算')
        st.caption('以下试算未经历史回测验证，仅供人工核对公式是否合理。试算不计入正式草稿，也不可下载。')
        st.dataframe([{'税种': t.tax, '申报栏位': t.label, '试算公式': t.formula,
                       '试算金额（元）': f'{t.amount:,.2f}' if t.amount is not None else '待补核',
                       '期间': t.period, '状态': t.status}
                      for t in trials], hide_index=True)


def main():
    st.set_page_config(page_title='申报工作台 · Tax Compiler', layout='wide', initial_sidebar_state='auto')
    st.html(STYLE)
    company = os.getenv('TAX_COMPANY', '默认企业')
    home = WORKSPACE_ROOT / workspace_key(company)
    with st.sidebar:
        service = _connection(company)
    st.html('<div class="eyebrow">TAX REPORTING &nbsp; / &nbsp; 企业申报</div>')
    st.title('申报工作台')
    summary = inventory(home)
    _summary(summary)
    queued = _submit(home, service, summary)
    result = st.session_state.get('result')
    if result and result.revision != summary.revision:
        st.session_state.pop('result', None)
        st.warning('企业资料已在其他窗口更新，请重新生成。')
    elif result and not queued and service:
        _results(home, result)
    elif not queued:
        if summary.last_model:
            st.text(f'上次审阅  ·  {summary.last_model}  ·  {summary.reviewed_at}')
        for message in summary.pending:
            st.text(message)
    st.caption('本地财税资料  /  本系统生成待复核草稿，不会向税务机关提交申报。')


if __name__ == '__main__':
    try:
        main()
    except ValueError as exc:
        st.text(str(exc))
    except OSError:
        st.error('本机资料读写失败，请检查目录权限、文件占用和磁盘空间。')
