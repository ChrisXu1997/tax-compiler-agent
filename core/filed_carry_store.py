"""Store confirmed VAT carryover separately from learned rules and drafts."""

from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
import re

from filelock import FileLock, Timeout
from pydantic import Field, ValidationError

from .data_io import atomic_write, read_path
from .schema import GENERAL_MAIN_LAYOUTS, PERIOD_PATTERN, VAT_INPUT_TRANSFER, Return, RuleModel, RuleSet, parse_amount
from .taxpayer import FINGERPRINT_PATTERN, same_taxpayer
from .vat_carry import VAT_CARRY_KEYS, prior_period, verified_closing

STORE_VERSION = 1
MAX_SAVED_PERIODS = 12
LOCK_TIMEOUT = 5


class FiledBalance(RuleModel):
    period: str = Field(pattern=f"^{PERIOD_PATTERN}$")
    opening: Decimal = Field(ge=0)
    closing: Decimal = Field(ge=0)
    layout: str


class FiledStore(RuleModel):
    version: int
    anchor_period: str = Field(pattern=f"^{PERIOD_PATTERN}$")
    anchor_closing: Decimal = Field(ge=0)
    filings: list[FiledBalance] = Field(min_length=1, max_length=MAX_SAVED_PERIODS)
    taxpayer: str | None = Field(default=None, pattern=f"^{FINGERPRINT_PATTERN}$")

    def validate_series(self) -> None:
        if self.version != STORE_VERSION:
            raise ValueError("已申报留抵文件的版本不受支持。")
        parse_amount(self.anchor_closing)
        prior = None
        for item in self.filings:
            if item.layout not in GENERAL_MAIN_LAYOUTS or item.period[4] != self.anchor_period[4] or item.period <= self.anchor_period:
                raise ValueError("已申报留抵文件的所属期或主表类型无效。")
            parse_amount(item.opening)
            parse_amount(item.closing)
            if prior is not None and (prior.period != prior_period(item.period) or prior.closing != item.opening):
                raise ValueError("已申报留抵文件的期间或开期金额不连续。")
            prior = item
        first = self.filings[0]
        if prior_period(first.period) == self.anchor_period:
            if first.opening != self.anchor_closing:
                raise ValueError("已申报留抵文件与规则的结转起点不一致。")
        elif len(self.filings) < MAX_SAVED_PERIODS:
            raise ValueError("已申报留抵文件缺少从规则起点开始的期间。")


@dataclass(frozen=True)
class CarryHistory:
    balances: dict[str, Decimal]
    newest: FiledBalance | None
    notice: str | None = None

    @property
    def stale(self) -> bool:
        return self.notice is not None


def _read(path: Path) -> FiledStore | None:
    try:
        contents = read_path(path)
    except FileNotFoundError:
        return None
    try:
        store = FiledStore.model_validate_json(contents)
    except ValidationError as exc:
        raise ValueError("已申报留抵文件结构无效。") from exc
    store.validate_series()
    return store


def _matches_anchor(store: FiledStore, ruleset: RuleSet) -> bool:
    return store.anchor_period == ruleset.periods[-1] and store.anchor_closing == ruleset.vat_filed_closing


def load_filed_carry(path: Path, ruleset: RuleSet) -> CarryHistory:
    if ruleset.vat_filed_closing is None:
        return CarryHistory({}, None)
    store = _read(path)
    if store is None:
        return CarryHistory({}, None)
    if store.taxpayer != ruleset.taxpayer:
        if ruleset.taxpayer is None:
            message = "当前规则缺少企业识别号。请用带识别号的历史资料编译企业规则，再读取已申报留抵。"
        elif store.taxpayer is None:
            message = "旧留抵记录缺少企业指纹。请从规则训练结束后的首期核对并重新登记。"
        else:
            message = "已申报留抵记录属于另一家企业。请选择当前企业的留抵记录。"
        return CarryHistory({}, None, message)
    if not _matches_anchor(store, ruleset):
        return CarryHistory({}, None, "已申报留抵记录与规则的训练截止期或余额不同，请从规则训练结束后的首期重新登记。")
    return CarryHistory({item.period: item.closing for item in store.filings}, store.filings[-1])


def filed_balance(form: Return, *, input_transfer: bool = False) -> FiledBalance:
    layouts = form.source_layouts & GENERAL_MAIN_LAYOUTS
    closing = verified_closing([form], input_transfer=input_transfer) if len(layouts) == 1 else None
    if closing is None:
        raise ValueError("请提供一般纳税人已申报主表。主表须有完整、可勾稽的期初和期末留抵，且没有未建模调整。")
    if not re.fullmatch(PERIOD_PATTERN, form.period):
        raise ValueError("已申报主表的所属期无效。")
    return FiledBalance(period=form.period, opening=form.amounts[VAT_CARRY_KEYS["opening"]], closing=closing,
                        layout=next(iter(layouts)))


def save_filed_carry(path: Path, ruleset: RuleSet, form: Return) -> FiledBalance:
    taxpayer = same_taxpayer((ruleset.taxpayer, form.taxpayer))
    if ruleset.vat_filed_closing is None:
        raise ValueError("工作区尚无经历史验证的增值税留抵规则。")
    item = filed_balance(form, input_transfer=any(rule.field == VAT_INPUT_TRANSFER.key for rule in ruleset.rules))
    anchor = ruleset.periods[-1]
    if item.period[4] != anchor[4] or item.period <= anchor:
        raise ValueError("已申报主表须与规则申报频率一致，且所属期晚于训练截止期。")
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with FileLock(path.with_name(f"{path.name}.lock"), timeout=LOCK_TIMEOUT):
            stored = _read(path)
            existing = []
            if stored is not None:
                if stored.taxpayer is not None and stored.taxpayer != taxpayer:
                    raise ValueError("已有留抵记录的企业指纹不匹配，请为当前企业指定独立的留抵记录文件。")
                if stored.taxpayer == taxpayer and _matches_anchor(stored, ruleset):
                    existing = stored.filings
            if existing and item.period < existing[-1].period:
                raise ValueError("该份申报早于工作区最新已存结转。请保留后续已申报结转链并人工核对更正。")
            if existing and item == existing[-1]:
                return item
            if existing and item.period == existing[-1].period:
                existing = existing[:-1]
            previous = existing[-1] if existing else None
            expected_period = previous.period if previous is not None else anchor
            expected_opening = previous.closing if previous is not None else ruleset.vat_filed_closing
            if prior_period(item.period) != expected_period:
                raise ValueError(f"申报期间存在断档，请先核对并保存 {prior_period(item.period)} 的申报主表。")
            if item.opening != expected_opening:
                raise ValueError(f"{item.period} 已申报主表上期留抵与 {expected_period} 已保存期末留抵不一致。")
            store = FiledStore(version=STORE_VERSION, anchor_period=anchor, anchor_closing=ruleset.vat_filed_closing,
                               filings=[*existing, item][-MAX_SAVED_PERIODS:], taxpayer=taxpayer)
            atomic_write(path, store.model_dump_json(indent=2) + "\n")
    except Timeout as exc:
        raise ValueError("另一会话正在保存该企业已申报留抵，请稍后重试。") from exc
    return item
