"""Persist company-specific rule sets for the local filing workflow."""

from hashlib import sha256
import json
from pathlib import Path
from unicodedata import normalize

from filelock import FileLock, Timeout

from .data_io import MAX_FILE_BYTES, atomic_write, read_path
from .filing_workflow import Rules, validate_rulebook
from .rule_compiler import parse_rules
from .schema import (
    FORM_BY_KEY, LAYOUT_TAX, STAMP, STAMP_SETTLEMENT_LABELS, VAT, VAT_INPUT_TRANSFER, VAT_SPECIAL_INVOICE_INPUT, RuleSet,
    field_tax, stamp_topics, unified_sales_rates,
)
from .tax_executor import validate_formulas
from .taxpayer import same_taxpayer

WORKSPACE_ROOT = Path(__file__).resolve().parents[1] / "data" / "workspaces"
MAX_WORKSPACE_NAME = 80
WRITE_LOCK_TIMEOUT = 5


def workspace_key(name: str) -> str:
    clean = normalize("NFC", name).strip()
    if not clean or len(clean) > MAX_WORKSPACE_NAME or not clean.isprintable():
        raise ValueError(f"工作区名称须为 1 至 {MAX_WORKSPACE_NAME} 个可显示字符。")
    return sha256(clean.encode("utf-8")).hexdigest()


def _rule_path(root: Path, key: str) -> Path:
    return root / key / "rules.json"


def load_workspace_rules(root: Path, key: str) -> RuleSet | None:
    rules = load_workspace_rulebook(root, key)
    if rules is not None and len(rules) != 1:
        raise ValueError("该企业有多个申报期间口径，请读取整套企业规则。")
    return rules[0] if rules is not None else None


def load_workspace_rulebook(root: Path, key: str) -> Rules | None:
    return _load_rulebook(_rule_path(root, key))


def _load_rulebook(path: Path) -> Rules | None:
    try:
        return parse_rulebook(read_path(path))
    except FileNotFoundError:
        return None


def save_workspace_rules(root: Path, key: str, ruleset: RuleSet) -> None:
    save_workspace_rulebook(root, key, (ruleset,))


def dump_rulebook(rules: Rules) -> str:
    validate_rulebook(rules)
    for ruleset in rules:
        validate_formulas(ruleset)
    if len(rules) == 1:
        return rules[0].model_dump_json(indent=2) + "\n"
    return json.dumps({"rulebook_version": 1, "rule_sets": [rule.model_dump(mode="json") for rule in rules]},
                      ensure_ascii=False, indent=2) + "\n"


def parse_rulebook(data: bytes) -> Rules:
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("规则文件大小超过 10 MiB。")
    try:
        document = json.loads(data)
    except (ValueError, RecursionError) as exc:
        raise ValueError("企业规则文件不是有效的 JSON。") from exc
    if not isinstance(document, dict) or "rulebook_version" not in document:
        return (parse_rules(data),)
    entries = document.get("rule_sets")
    if (document.keys() != {"rulebook_version", "rule_sets"} or document["rulebook_version"] != 1
            or not isinstance(entries, list) or len(entries) != 2):
        raise ValueError("企业规则文件的版本或规则集结构不受支持。")
    rules = tuple(parse_rules(json.dumps(entry).encode("utf-8")) for entry in entries)
    validate_rulebook(rules)
    return rules


def _portion(ruleset: RuleSet, taxes: set[str]) -> RuleSet:
    if taxes == ruleset.historical_tax_burden.keys():
        return ruleset
    return ruleset.model_copy(update={
        "historical_tax_burden": {tax: value for tax, value in ruleset.historical_tax_burden.items() if tax in taxes},
        "rules": [rule for rule in ruleset.rules if FORM_BY_KEY[rule.field].tax in taxes],
        "unresolved_fields": [key for key in ruleset.unresolved_fields if FORM_BY_KEY[key].tax in taxes],
        "historical_unmapped_fields": [key for key in ruleset.historical_unmapped_fields
                                       if field_tax(key) in taxes or field_tax(key) is None],
        "source_layouts": [layout for layout in ruleset.source_layouts if LAYOUT_TAX[layout] in taxes],
        "small_vat_mode": ruleset.small_vat_mode if VAT in taxes else None,
        "vat_filed_closing": ruleset.vat_filed_closing if VAT in taxes else None,
    })


def _merge_update(previous: Rules, current: Rules) -> Rules:
    taxpayer = same_taxpayer(rule.taxpayer for rule in (*previous, *current))
    updated = {tax: ruleset for ruleset in current for tax in ruleset.historical_tax_burden}
    saved = list(current)
    for prior in previous:
        for tax in prior.historical_tax_burden.keys() & updated.keys():
            incoming = updated[tax]
            if incoming.ledger_source != prior.ledger_source:
                raise ValueError(f"{tax}的财务资料类型有变化，请使用对应规则工作区。")
            if tax == VAT and (incoming.small_vat_mode is None) != (prior.small_vat_mode is None):
                raise ValueError("增值税纳税人类型发生变化，请为变更后口径建立单独的工作区。")
            if tax == VAT and prior.vat_filed_closing is not None and incoming.vat_filed_closing is None:
                raise ValueError("增值税历史留抵依据不足，请保留含有效结转的连续历史申报资料。")
            if tax == VAT and any(rule.field == VAT_INPUT_TRANSFER.key for rule in prior.rules) and not any(
                rule.field == VAT_INPUT_TRANSFER.key for rule in incoming.rules
            ):
                raise ValueError("进项税额转出缺少可验证的历史来源，工作区保留已有规则。")
            if tax == VAT and any(rule.field == VAT_SPECIAL_INVOICE_INPUT.key for rule in prior.rules) and not any(
                rule.field == VAT_SPECIAL_INVOICE_INPUT.key for rule in incoming.rules
            ):
                raise ValueError("专用发票进项税额缺少可验证的历史来源，工作区保留已有规则。")
            if tax == VAT and not unified_sales_rates(spec.key for spec in prior.form()) <= unified_sales_rates(
                spec.key for spec in incoming.form()
            ):
                raise ValueError("新版增值税历史销售附表的税率覆盖有所退化，请补齐对应税率的申报资料。")
            if tax == STAMP and not set(stamp_topics(spec.key for spec in prior.form())) <= set(
                stamp_topics(spec.key for spec in incoming.form())
            ):
                raise ValueError("印花税历史税目覆盖有所退化，请补齐对应税目的申报资料。")
            if tax == STAMP and ({rule.field for rule in prior.rules} & STAMP_SETTLEMENT_LABELS.keys()) - {
                rule.field for rule in incoming.rules
            }:
                raise ValueError("印花税结算栏位覆盖有所退化，请核对减免与已缴资料。")
            if incoming.periods[-1][4] != prior.periods[-1][4]:
                raise ValueError(f"{tax}已有其他期间口径的规则，请为申报口径变更单独设立工作区。")
            if incoming.periods[-1] < prior.periods[-1]:
                raise ValueError(f"{tax}本次编译的最后历史期间早于工作区现有规则。")
            if not set(_portion(incoming, {tax}).unresolved_fields) <= set(prior.unresolved_fields):
                raise ValueError(f"{tax}本次编译的栏位覆盖有所退化，请检查历史资料后再更新工作区。")
        if remaining := prior.historical_tax_burden.keys() - updated.keys():
            saved.append(_portion(prior, remaining))
    return tuple(rule.model_copy(update={"taxpayer": taxpayer}) for rule in saved)


def save_workspace_rulebook(root: Path, key: str, rules: Rules) -> Rules:
    return save_rulebook(_rule_path(root, key), rules)


def save_rulebook(path: Path, rules: Rules) -> Rules:
    """Validate, merge and atomically save a rulebook at the given path."""
    validate_rulebook(rules)
    if any(not any(FORM_BY_KEY[rule.field].tax == tax and not FORM_BY_KEY[rule.field].audit
                   for rule in ruleset.rules)
           for ruleset in rules for tax in ruleset.historical_tax_burden):
        raise ValueError("有税种未获得可用申报规则，规则文件保留已有规则。")
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with FileLock(path.with_name(f"{path.name}.lock"), timeout=WRITE_LOCK_TIMEOUT):
            saved = _merge_update(_load_rulebook(path) or (), rules)
            content = dump_rulebook(saved).encode("utf-8")
            if len(content) > MAX_FILE_BYTES:
                raise ValueError("合并后的规则文件超过 10 MiB，规则文件保留已有规则。")
            atomic_write(path, content)
    except Timeout as exc:
        raise ValueError("另一个会话正在保存此企业的规则，请稍后重试。") from exc
    return saved
