"""Local entry points for rule compilation, execution and the mock blind test."""

import argparse
from dataclasses import asdict, replace
import json
from pathlib import Path
import sys
from tempfile import mkdtemp

from core.cumulative_cache import load_cumulative, remember_cumulative
from core.data_io import (
    atomic_write, parse_history_bundle, parse_ledger, parse_ledger_uploads, parse_return, parse_return_uploads,
    read_path,
)
from core.draft_export import draft_xlsx
from core.filed_carry_store import load_filed_carry, save_filed_carry
from core.financial_cache import CacheTaxpayerMismatch
from core.filing_verify import compare_run, comparison_xlsx, compile_blind_rules
from core.filing_workflow import FilingRun, Rules, compile_company_rules, execute_company, validate_input_taxpayer
from core.monthly_cache import load_months, remember_months
from core.profit_cache import load_profit, remember_profit
from core.review_notes import ReviewNotes
from core.rule_compiler import compile_rules, load_rules, save_rules
from core.schema import LEDGER_SOURCE, VAT_OUTPUT_AUDIT, Ledger, Return, RuleSet
from core.tax_executor import Draft, execute, render_workpaper
from core.workspace import dump_rulebook, parse_rulebook, save_rulebook
from mock_data_generator import DEFAULT_MOCK_DIR, HOLDOUT_PERIOD, RIGHTS_CODE, TRAINING_PERIODS, ledger_path, return_path


def read_ledger(path: Path) -> Ledger:
    return parse_ledger(path.name, read_path(path))


def read_return(path: Path) -> Return:
    return parse_return(path.name, read_path(path))


def write_draft(directory: Path, draft: Draft, ruleset: RuleSet, *, scope_suffix: bool = False) -> None:
    stem = f"{draft.period}_{'_'.join(draft.tax_burden)}" if scope_suffix else draft.period
    payload = asdict(replace(draft, taxpayer_identity=None))
    payload.pop("taxpayer_identity")
    payload.update(review_status=draft.review_status, review_reasons=draft.review_reasons)
    for row, line in zip(payload['lines'], draft.lines):
        row.update(review_status=line.review_status, review_reasons=line.review_reasons)
    atomic_write(directory / f"{stem}_draft.json",
                 json.dumps(payload, ensure_ascii=False, indent=2, default=str) + "\n")
    atomic_write(directory / f"{stem}_review.md", render_workpaper(draft, ruleset))
    atomic_write(directory / f"{stem}_draft.xlsx", draft_xlsx(draft, ruleset.source_layouts))


def _print_alerts(draft: Draft) -> None:
    for alert in draft.alerts:
        print(f"[{alert.code}] {alert.label} · {alert.message}")


def _demo(args) -> None:
    ledgers = [read_ledger(ledger_path(args.data_dir, period)) for period in TRAINING_PERIODS]
    declarations = [read_return(return_path(args.data_dir, period)) for period in TRAINING_PERIODS]
    ruleset = compile_rules(ledgers, declarations, offline=args.offline)
    if ruleset.unresolved_fields:
        raise ValueError(f"仿真盲测要求覆盖全部已知栏位，待补规则：{', '.join(ruleset.unresolved_fields)}。")
    rule_path = args.output_dir / "rules.json"
    save_rules(rule_path, ruleset)
    ruleset = load_rules(rule_path)
    draft = execute(read_ledger(ledger_path(args.data_dir, HOLDOUT_PERIOD)), ruleset)
    write_draft(args.output_dir, draft, ruleset)

    # Only now open the holdout tax return, for verification against synthetic truth.
    actual = read_return(return_path(args.data_dir, HOLDOUT_PERIOD)).amounts
    comparable = actual.copy()
    comparable["vat_due"] -= actual["vat_rights_output"]
    comparable["stamp_booked"] = actual["stamp_goods_due"] + actual["stamp_rights_due"]
    comparable[VAT_OUTPUT_AUDIT.key] = actual["vat_goods_output"] + actual["vat_service_output"] + actual["vat_rights_output"]
    if any(line.amount != comparable[line.field] for line in draft.lines):
        raise ValueError("草稿与仿真申报表已覆盖栏位的金额不一致。")
    if not any(item.code == "NEW_ACCOUNT" and RIGHTS_CODE in item.message for item in draft.alerts):
        raise ValueError(f"盲测未捕捉到新增科目 {RIGHTS_CODE}。")
    if not any(item.code == "BURDEN_DRIFT" for item in draft.alerts):
        raise ValueError("盲测未捕捉到预设的税负率漂移。")
    for line in draft.lines:
        if not line.audit:
            print(f"{line.label}: {line.amount:,.2f} 元")
    _print_alerts(draft)
    print(f"盲测通过。{len(ruleset.rules)} 条规则，编译方式 {ruleset.compiler}。{args.output_dir.resolve()}")


def _print_input_notice(report: str) -> None:
    print(report, file=sys.stderr)


def _compile(args) -> None:
    if args.bundle is not None:
        if args.ledgers or args.returns:
            raise ValueError("使用 --bundle 时请将账表及申报表放入同一个 ZIP。")
        ledgers, declarations = parse_history_bundle(
            args.bundle.name, read_path(args.bundle), notice=_print_input_notice,
        )
    else:
        if not args.ledgers or not args.returns:
            raise ValueError("请提供 --bundle，或同时提供 --ledgers 和 --returns。")
        ledgers = parse_ledger_uploads(((path.name, read_path(path)) for path in args.ledgers),
                                       separate_sources=True, notice=_print_input_notice)
        declarations = parse_return_uploads((path.name, read_path(path)) for path in args.returns)
    try:
        previous = parse_rulebook(read_path(args.rules))
    except FileNotFoundError:
        previous = ()
    validate_input_taxpayer((*ledgers, *declarations), previous)
    notes = ReviewNotes.parse((path.name, read_path(path)) for path in args.notes)
    rules = compile_company_rules(ledgers, declarations, offline=args.offline, previous=previous,
                                  notes=notes, share_notes=args.share_notes)
    saved = save_rulebook(args.rules, rules)
    for ruleset in saved:
        taxes = "、".join(ruleset.historical_tax_burden)
        print(f"{taxes}已保存 {len(ruleset.rules)} 条规则，{len(ruleset.unresolved_fields)} 栏待补。"
              f"编译来源 {ruleset.compiler}。")
        print("训练期间 · " + "、".join(ruleset.periods))
        print("训练资料 · " + ("科目余额表" if ruleset.ledger_source == LEDGER_SOURCE else "利润表"))
    print(args.rules.resolve())


def _execute(args) -> None:
    rules = parse_rulebook(read_path(args.rules))
    run = _run_current(args, rules, update_cache=True)
    if not run.drafts:
        raise ValueError(" ".join(run.notices))
    for notice in run.notices:
        print(f"[PERIOD_INPUT] {notice}")
    for item in run.drafts:
        write_draft(args.output_dir, item.draft, item.rules, scope_suffix=len(rules) > 1)
        _print_alerts(item.draft)
        print(f"已保存 {item.draft.period} {'、'.join(item.draft.tax_burden)}草稿和复核底稿。")
    print(args.output_dir.resolve())


def _verify(args) -> int:
    rules = parse_rulebook(read_path(args.rules))
    return _compare_run(_run_current(args, rules), args.filed_returns, args.output_dir, check=args.check)


def _blind_test(args) -> int:
    historical, declarations = parse_history_bundle(
        args.bundle.name, read_path(args.bundle), notice=_print_input_notice,
    )
    current = parse_ledger_uploads(((path.name, read_path(path)) for path in args.ledger),
                                    separate_sources=True, notice=_print_input_notice)
    rules = compile_blind_rules(historical, declarations, current, offline=args.offline)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    destination = Path(mkdtemp(prefix="blind-test-", dir=args.output_dir))
    path = destination / "rules.json"
    atomic_write(path, dump_rulebook(rules))
    rules = parse_rulebook(read_path(path))
    print(f"盲测产物目录 {destination.resolve()}")
    run = execute_company(current, rules)
    if not run.drafts:
        raise ValueError("无法从留出账表生成草稿。" + " ".join(run.notices))
    for item in run.drafts:
        write_draft(destination, item.draft, item.rules, scope_suffix=len(rules) > 1)
    return _compare_run(run, args.filed_returns, destination, check=True)


def _compare_run(run: FilingRun, files: list[Path], output_dir: Path, *, check: bool) -> int:
    # Filed values are first read after the calculation has finished.
    declarations = parse_return_uploads((path.name, read_path(path)) for path in files)
    report = compare_run(run, declarations)
    for draft, comparison in report.comparisons:
        name = f"{draft.period}_{'_'.join(draft.tax_burden)}_comparison.xlsx"
        path = output_dir / name
        atomic_write(path, comparison_xlsx(comparison))
        print(" · ".join(f"{status} {count} 栏" for status, count in comparison.counts.items()))
        print(path.resolve())
    for notice in report.notices:
        print(notice)
    return 2 if check and not report.passed else 0


def _carry_rule(rules: Rules) -> RuleSet:
    rule = next((rule for rule in rules if rule.vat_filed_closing is not None), None)
    if rule is None:
        raise ValueError("企业规则尚无经历史验证的增值税留抵规则。")
    return rule


def _run_current(args, rules: Rules, *, update_cache: bool = False) -> FilingRun:
    balances = None
    if args.filed_state is not None:
        state = load_filed_carry(args.filed_state, _carry_rule(rules))
        if state.notice:
            print(f"[STALE_FILED_CARRY] {state.notice}", file=sys.stderr)
        balances = state.balances
    ledgers = parse_ledger_uploads(((path.name, read_path(path)) for path in args.ledger),
                                   separate_sources=True, notice=_print_input_notice)
    taxpayer = validate_input_taxpayer(ledgers, rules)
    notices = []

    def use_cache(path, handler, *inputs):
        if path is not None:
            try:
                return handler(path, *inputs, taxpayer=taxpayer)
            except CacheTaxpayerMismatch as exc:
                notices.append(str(exc))
        return ()

    months = (use_cache(args.monthly_state, remember_months, ledgers, rules) if update_cache
              else use_cache(args.monthly_state, load_months, rules))
    cumulative = (use_cache(args.cumulative_state, remember_cumulative, ledgers) if update_cache
                  else use_cache(args.cumulative_state, load_cumulative))
    profit = (use_cache(args.profit_state, remember_profit, ledgers, rules) if update_cache
              else use_cache(args.profit_state, load_profit))
    run = execute_company(ledgers, rules, filed_balances=balances, supporting_months=months,
                          supporting_cumulative=cumulative, supporting_profit=profit)
    return FilingRun(run.drafts, (*notices, *run.notices))


def _record_vat(args) -> None:
    rule = _carry_rule(parse_rulebook(read_path(args.rules)))
    item = save_filed_carry(args.filed_state, rule, read_return(args.filed_return))
    print(f"已保存 {item.period} 期末留抵 {item.closing:,.2f} 元。")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(required=True)
    demo = commands.add_parser("demo", help="编译前四期并验证第五期盲测")
    demo.add_argument("--data-dir", type=Path, default=DEFAULT_MOCK_DIR)
    demo.add_argument("--output-dir", type=Path, default=Path("output"))
    demo.add_argument("--offline", action="store_true")
    demo.set_defaults(run=_demo)
    compiler = commands.add_parser("compile", help="按期间配对历史账表并保存规则")
    compiler.add_argument("--ledgers", nargs="+", type=Path)
    compiler.add_argument("--returns", nargs="+", type=Path)
    compiler.add_argument("--bundle", type=Path, help="同时包含历史账表和申报表的 ZIP")
    compiler.add_argument("--rules", type=Path, default=Path("rules.json"))
    compiler.add_argument("--offline", action="store_true")
    compiler.add_argument('--notes', nargs='+', type=Path, default=[], help='同企业 UTF-8 TXT 或 MD 复核笔记，默认仅本地检索')
    compiler.add_argument('--share-notes', action='store_true', help='授权配置的模型读取命中片段，请先脱敏')
    compiler.set_defaults(run=_compile)
    executor = commands.add_parser("execute", help="加载企业规则并生成对应税种和期间的草稿")
    executor.add_argument("--ledger", "--ledgers", nargs="+", type=Path, required=True)
    executor.add_argument("--rules", type=Path, default=Path("rules.json"))
    executor.add_argument("--filed-state", type=Path, help="读取企业本地已申报留抵记录")
    executor.add_argument("--monthly-state", type=Path, help="读取并保存用于季度合计的本地月度账表")
    executor.add_argument("--cumulative-state", type=Path, help="读取并保存企业本地累计余额表快照")
    executor.add_argument("--profit-state", type=Path, help="读取并保存企业本地利润表累计收入")
    executor.add_argument("--output-dir", type=Path, default=Path("output"))
    executor.set_defaults(run=_execute)
    verify = commands.add_parser("verify", help="用独立已申报税表核对本期草稿")
    verify.add_argument("--ledger", "--ledgers", nargs="+", type=Path, required=True)
    verify.add_argument("--rules", type=Path, default=Path("rules.json"))
    verify.add_argument("--filed-state", type=Path, help="读取企业本地已申报留抵记录")
    verify.add_argument("--monthly-state", type=Path, help="读取用于季度合计的本地月度账表")
    verify.add_argument("--cumulative-state", type=Path, help="读取企业本地累计余额表快照")
    verify.add_argument("--profit-state", type=Path, help="读取企业本地利润表累计收入")
    verify.add_argument("--filed-returns", nargs="+", type=Path, required=True)
    verify.add_argument("--output-dir", type=Path, default=Path("output"))
    verify.add_argument("--check", action="store_true", help="有差异、缺项或风险预警时返回状态码 2")
    verify.set_defaults(run=_verify)
    blind = commands.add_parser("blind-test", help="隔离历史与留出资料，一次运行规则编译、草稿生成与严格验收")
    blind.add_argument("--bundle", type=Path, required=True, help="仅包含历史训练资料的 ZIP")
    blind.add_argument("--ledger", nargs="+", type=Path, required=True, help="留出期财务账表")
    blind.add_argument("--filed-returns", nargs="+", type=Path, required=True, help="仅在草稿写出后读取的留出期申报表")
    blind.add_argument("--output-dir", type=Path, default=Path("output"))
    blind.add_argument("--offline", action="store_true")
    blind.set_defaults(run=_blind_test)
    record = commands.add_parser("record-vat", help="登记已申报增值税主表的期末留抵")
    record.add_argument("--rules", type=Path, default=Path("rules.json"))
    record.add_argument("--filed-return", type=Path, required=True)
    record.add_argument("--filed-state", type=Path, required=True)
    record.set_defaults(run=_record_vat)
    args = parser.parse_args()
    try:
        return args.run(args) or 0
    except (OSError, ValueError) as exc:
        print(f"失败：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
