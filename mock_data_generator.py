"""Generate a reproducible five-quarter synthetic trade-company ledger."""

import argparse
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

from core.data_io import LEDGER_COLUMNS, LEDGER_SHEET, RETURN_COLUMNS, RETURN_SHEETS, write_tables
from core.schema import FORM, STAMP, VAT, money

DEFAULT_MOCK_DIR = Path(__file__).resolve().parent / "data" / "mock"
TRAINING_PERIODS = ("2025Q1", "2025Q2", "2025Q3", "2025Q4")
HOLDOUT_PERIOD = "2026Q1"
PERIODS = (*TRAINING_PERIODS, HOLDOUT_PERIOD)
COMPANY = "云帆科技贸易有限公司（仿真）"
SALES_CODE = "6001.01"
RIGHTS_CODE = "6001.05"
STAMP_EXPENSE_CODE = "6602.09"
GOODS_SHARE = Decimal("0.80")
STAMP_RATE = Decimal("0.0003")
GOODS_VAT_RATE = Decimal("0.13")
SERVICE_VAT_RATE = Decimal("0.06")
RIGHTS_SALES = Decimal(360000)
MONTHLY_OFFICE_SUPPLIES = Decimal(725)
GOODS_COST_SHARE = Decimal("0.55")
MONTHLY_REVENUE = (
    (340000, 285000, 410000), (415000, 460000, 389000), (375000, 515000, 464000),
    (512000, 399000, 615000), (452000, 517000, 597000),
)
MONTHLY_TAXABLE_PURCHASES = (
    (210000, 167000, 238000), (281000, 269000, 180000), (240000, 305000, 263000),
    (257000, 279000, 319000), (103000, 146000, 147000),
)
MONTHLY_MISC_EXPENSE = (
    (1080, 2520, 1780), (2600, 1050, 1400), (2990, 2400, 1670),
    (900, 1100, 2010), (1310, 2170, 2930),
)
ACCOUNTS = {
    "1002.01": "银行存款-基本户",
    "1122.01": "应收账款-境内客户",
    "1405.01": "库存商品-电子设备",
    "2202.01": "应付账款-境内供应商",
    "2221.01.01": "应交税费-应交增值税-销项税额",
    "2221.01.02": "应交税费-应交增值税-进项税额",
    SALES_CODE: "主营业务收入-商品销售及咨询",
    RIGHTS_CODE: "主营业务收入-软件著作权转让",
    "6401.01": "主营业务成本-电子设备",
    "6602.04": "管理费用-办公费",
    STAMP_EXPENSE_CODE: "管理费用-其他",
}


def ledger_path(directory: Path, period: str, suffix: str = ".xlsx") -> Path:
    return directory / f"{period}_ledger{suffix}"


def return_path(directory: Path, period: str, suffix: str = ".xlsx") -> Path:
    return directory / f"{period}_tax_return{suffix}"


def _quarter(index: int, period: str, balances: dict[str, Decimal]) -> tuple[list[dict], dict[str, list[dict]]]:
    debits: dict[str, Decimal] = defaultdict(Decimal)
    credits: dict[str, Decimal] = defaultdict(Decimal)

    def post(debit: str, credit: str, amount: Decimal) -> None:
        debits[debit] += amount
        credits[credit] += amount

    for sales, purchases, miscellaneous in zip(
        MONTHLY_REVENUE[index], MONTHLY_TAXABLE_PURCHASES[index], MONTHLY_MISC_EXPENSE[index]
    ):
        sales, purchases, miscellaneous = map(Decimal, (sales, purchases, miscellaneous))
        goods = sales * GOODS_SHARE
        output = money(goods * GOODS_VAT_RATE) + money((sales - goods) * SERVICE_VAT_RATE)
        post("1122.01", SALES_CODE, sales)
        post("1122.01", "2221.01.01", output)
        post("1405.01", "2202.01", purchases)
        post("2221.01.02", "2202.01", money(purchases * GOODS_VAT_RATE))
        post("6401.01", "1405.01", money(goods * GOODS_COST_SHARE))
        post(STAMP_EXPENSE_CODE, "1002.01", money(goods * STAMP_RATE))
        post(STAMP_EXPENSE_CODE, "1002.01", miscellaneous)
        post("6602.04", STAMP_EXPENSE_CODE, miscellaneous)
        post("6602.04", "1002.01", MONTHLY_OFFICE_SUPPLIES)
    rights = RIGHTS_SALES if period == HOLDOUT_PERIOD else Decimal(0)
    rights_output = money(rights * SERVICE_VAT_RATE)
    rights_stamp = money(rights * STAMP_RATE)
    if rights:
        post("1122.01", RIGHTS_CODE, rights)
        post("1122.01", "2221.01.01", rights_output)
        post(STAMP_EXPENSE_CODE, "1002.01", rights_stamp)

    ledger = []
    for code, name in ACCOUNTS.items():
        if code == RIGHTS_CODE and not rights:
            continue
        opening = balances.get(code, Decimal(0))
        debit, credit = debits[code], credits[code]
        closing = opening + debit - credit
        balances[code] = closing
        ledger.append(dict(zip(LEDGER_COLUMNS, (period, code, name, debit, credit))) | {
            "企业": COMPANY, "期初余额（借正贷负）": opening, "期末余额（借正贷负）": closing,
        })

    sales = Decimal(sum(MONTHLY_REVENUE[index]))
    goods = sales * GOODS_SHARE
    services = sales - goods
    goods_output = money(goods * GOODS_VAT_RATE)
    service_output = money(services * SERVICE_VAT_RATE)
    input_tax = money(Decimal(sum(MONTHLY_TAXABLE_PURCHASES[index])) * GOODS_VAT_RATE)
    values = {
        "stamp_goods_base": goods, "stamp_goods_due": money(goods * STAMP_RATE),
        "vat_goods_sales": goods, "vat_service_sales": services, "vat_goods_output": goods_output,
        "vat_service_output": service_output, "vat_input_tax": input_tax,
        "vat_due": goods_output + service_output + rights_output - input_tax,
    }
    stamp_sheet, vat_sheet = RETURN_SHEETS
    declarations: dict[str, list[dict]] = {stamp_sheet: [], vat_sheet: []}
    tax_sheets = {STAMP: stamp_sheet, VAT: vat_sheet}
    for spec in FORM:
        if not spec.audit:
            declarations[tax_sheets[spec.tax]].append(dict(zip(
                RETURN_COLUMNS, (period, spec.tax, spec.key, spec.label, values[spec.key])
            )))
    if rights:
        for tax, key, label, amount in (
            (STAMP, "stamp_rights_base", "著作权转让计税依据", rights),
            (STAMP, "stamp_rights_due", "著作权转让模拟应纳印花税", rights_stamp),
            (VAT, "vat_rights_sales", "著作权转让模拟销售额", rights),
            (VAT, "vat_rights_output", "著作权转让模拟销项税额", rights_output),
        ):
            declarations[tax_sheets[tax]].append(dict(zip(RETURN_COLUMNS, (period, tax, key, label, amount))))
    return ledger, declarations


def _opening_balances() -> dict[str, Decimal]:
    return {"1002.01": Decimal(2000000), "1405.01": Decimal(1000000), "2202.01": Decimal(-3000000)}


def automatic_example() -> bytes:
    """Mixed example for a fresh local workspace. Never include the holdout return."""
    from io import BytesIO
    import json
    from zipfile import ZipFile, ZIP_DEFLATED

    balances = _opening_balances()
    buffer = BytesIO()
    custom = ['期间,税种,栏位编码,栏位名称,申报金额']
    with ZipFile(buffer, 'w', compression=ZIP_DEFLATED) as archive:
        for i, period in enumerate(PERIODS):
            ledger, sheets = _quarter(i, period, balances)
            archive.writestr(f'{period}_账表.json', json.dumps(ledger, ensure_ascii=False, default=str))
            if period in TRAINING_PERIODS:
                rows = [row for sheet in sheets.values() for row in sheet]
                archive.writestr(f'{period}_申报.json', json.dumps(rows, ensure_ascii=False, default=str))
                expenses = sum(MONTHLY_MISC_EXPENSE[i]) + 3 * MONTHLY_OFFICE_SUPPLIES
                custom.append(f'{period},仿真费用附表,001,办公费发生额,{expenses:.2f}')
        archive.writestr('费用附表.tax.csv', '\n'.join(custom).encode('utf-8-sig'))
        archive.writestr('会计习惯.md', '服务等销售额 核对本季是否新增著作权转让业务。\n办公费发生额 核对报销单。')
    return buffer.getvalue()


def generate_mock_data(directory: Path = DEFAULT_MOCK_DIR) -> list[Path]:
    balances = _opening_balances()
    artifacts = []
    for index, period in enumerate(PERIODS):
        ledger, declarations = _quarter(index, period, balances)
        ledger_amounts = (*LEDGER_COLUMNS[-2:], "期初余额（借正贷负）", "期末余额（借正贷负）")
        for path, sheets, columns in (
            (ledger_path(directory, period), {LEDGER_SHEET: ledger}, ledger_amounts),
            (return_path(directory, period), declarations, (RETURN_COLUMNS[-1],)),
        ):
            write_tables(path, sheets, columns)
            artifacts.extend([path, path.with_suffix(".json")])
    return artifacts


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_MOCK_DIR)
    options = parser.parse_args()
    files = generate_mock_data(options.output_dir)
    print(f"已生成 {len(files)} 份仿真文件，期间 {PERIODS[0]} 至 {PERIODS[-1]}。")
    print(options.output_dir.resolve())
