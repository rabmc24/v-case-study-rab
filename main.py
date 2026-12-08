"""Calculate Fund I's returns, local NAVs and quarterly FX forward notionals."""

import argparse
import csv
import logging
import math
from calendar import monthrange
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Literal
from zipfile import BadZipFile

from dateutil.relativedelta import relativedelta
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from pydantic import BaseModel, Field, FiniteFloat, ValidationError, field_validator
from pyxirr import DayCount, xirr


FUND = "Fund I"
COLUMNS = {
    "ID": "record_id",
    "Fund Name": "fund_name",
    "Date": "payment_date",
    "Cashflow Type": "cashflow_type",
    "Local Currency": "local_currency",
    "Cashflow Amount Local": "amount_local",
    "Cashflow Amount Base": "amount_base",
    "Base Currency": "base_currency",
}
# Keep the forwards CSV header even when the fund needs no hedges.
TRADE_FIELDS = (
    "fund",
    "currency_pair",
    "trade_date",
    "delivery_date",
    "direction",
    "sell_currency",
    "buy_currency",
    "notional_currency",
    "notional_amount",
)
Currency = Literal["EUR", "GBP", "USD"]


class Cashflow(BaseModel):
    """One validated cashflow from the input worksheet."""

    record_id: int = Field(gt=0, strict=True)
    fund_name: str = Field(min_length=1)
    payment_date: date
    cashflow_type: Literal["Investment", "Interest", "Principal Repayment"]
    local_currency: Currency
    amount_local: FiniteFloat = Field(strict=True)
    amount_base: FiniteFloat = Field(strict=True)
    base_currency: Currency

    @field_validator("payment_date", mode="before")
    @classmethod
    def read_date(cls, value):

        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        if isinstance(value, str):
            cleaned = value.strip().removesuffix("`").strip()  # One source date has a trailing backtick.
            for pattern in ("%d/%m/%Y", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
                try:
                    return datetime.strptime(cleaned, pattern).date()
                except ValueError:
                    continue
        raise ValueError("expected an Excel date, DD/MM/YYYY or YYYY-MM-DD")


def read_record(values, row_number):
    for field, value in values.items():
        if isinstance(value, str):
            values[field] = value.strip()

    record_id = values["record_id"]
    if isinstance(record_id, float) and record_id.is_integer():
        values["record_id"] = int(record_id)
    location = f"Excel row {row_number} (ID {record_id})"

    # The original workbook uses a typo'd 'GPB' for a 'GBP' cashflow.
    if values["local_currency"] == "GPB":
        logging.warning("%s: corrected local_currency from GPB to GBP", location)
        values["local_currency"] = "GBP"

    try:
        record = Cashflow.model_validate(values)
    except ValidationError as error:
        raise ValueError(f"{location}: {error}") from error

    if isinstance(values["payment_date"], str):
        logging.warning(
            "%s: parsed payment_date %r as %s", location, values["payment_date"], record.payment_date
        )
    for field in ("amount_local", "amount_base"):
        amount = getattr(record, field)
        if record.cashflow_type == "Investment" and amount > 0:
            raise ValueError(f"{location}: {field} is positive for an investment")
        if record.cashflow_type != "Investment" and amount < 0:
            raise ValueError(f"{location}: {field} is negative for a receipt")
    return record


def load_cashflows(path):
    # Formula cells must have cached values saved in the workbook.
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook.worksheets[0].iter_rows(values_only=True)
        headers = next(rows, ())
        for name in COLUMNS:
            if headers.count(name) != 1:
                raise ValueError(f"Excel row 1: expected exactly one column named {name!r}")

        records = []
        seen_ids = set()
        for row_number, row in enumerate(rows, start=2):
            if all(value is None for value in row):
                continue

            cells = dict(zip(headers, row))
            values = {field: cells.get(name) for name, field in COLUMNS.items()}

            record = read_record(values, row_number)
            if record.record_id in seen_ids:
                raise ValueError(f"Excel row {row_number}: duplicate record ID {record.record_id}")
            seen_ids.add(record.record_id)
            records.append(record)
        return records
    finally:
        workbook.close()

# Discount the remaining signed cashflows, including any payment due today.
def nav_on_date(series, annual_rate, valuation_date):
    payments = []
    for payment_date, amount in series.items():
        if payment_date >= valuation_date:
            years = (payment_date - valuation_date).days / 365
            payments.append(amount / (1 + annual_rate) ** years)
    return math.fsum(payments)

def annual_irr(series):
    if not series or min(series.values()) >= 0 or max(series.values()) <= 0:
        raise ValueError("XIRR requires positive and negative net cashflows on distinct dates")

    start = min(series)

    rate = xirr(sorted(series.items()), guess=0.0, day_count=DayCount.ACT_365F)

    if rate is None or not math.isfinite(rate) or rate <= -1:
        raise ValueError('XIRR did not converge to a usable annual rate')

    # At the XIRR, the signed cashflows discounted to the opening date sum to zero.
    residual = nav_on_date(series, rate, start)

    if abs(residual) >= 0.005:
        raise ValueError(f"Opening NAV {residual:.6f} did not reconcile to zero within half a cent")

    return rate


def hedge_dates(start, end):
    starts_at_month_end = start.day == monthrange(start.year, start.month)[1]
    # Targeting day 31 selects the last available day in any month.
    target_day = 31 if starts_at_month_end else start.day
    quarter = relativedelta(months=3, day=target_day)

    dates = [start]
    while dates[-1] < end:
        dates.append(min(dates[-1] + quarter, end))
    return dates


def forward_trade(currency, base_currency, trade_date, delivery_date, exposure):
    sell_currency = currency
    buy_currency = base_currency
    if exposure < 0:
        # Buy the local currency to cover the amount owed.
        sell_currency = base_currency
        buy_currency = currency
    return {
        "fund": FUND,
        "currency_pair": f"{base_currency}/{currency}",
        "trade_date": trade_date,
        "delivery_date": delivery_date,
        "direction": f"Buy {buy_currency} / Sell {sell_currency}",
        "sell_currency": sell_currency,
        "buy_currency": buy_currency,
        "notional_currency": currency,
        "notional_amount": f"{abs(exposure):.2f}",
    }


def currency_schedule(series, rate, currency, base_currency):
    # Value one currency on payment and roll dates, then hedge its remaining exposure.
    start, end = min(series), max(series)
    rolls = hedge_dates(start, end)
    # Each forward matures on the next roll date, so the final date opens no new trade.
    deliveries = dict(zip(rolls, rolls[1:]))
    nav_rows = []
    trades = []

    for day in sorted(set(series).union(rolls)):
        if day == start:
            nav = 0.0  # annual_irr already checked the opening NAV.
        else:
            nav = nav_on_date(series, rate, day)

        payment = series.get(day, 0.0)
        # Remove today's signed cashflow to size the hedge after settlement.
        exposure = nav - payment
        nav_rows.append({
            "fund": FUND,
            "valuation_date": day,
            "currency": currency,
            "reported_nav": f"{nav:.2f}",
            "signed_cashflow_on_date": f"{payment:.2f}",
            "post_payment_exposure": f"{exposure:.2f}",
        })
        if currency != base_currency and day in deliveries and round(exposure, 2) != 0:
            trades.append(forward_trade(currency, base_currency, day, deliveries[day], exposure))
    return nav_rows, trades


def irr_row(scope, currency, rate):
    return {
        "fund": FUND,
        "scope": scope,
        "currency": currency,
        "annual_irr_percent": f"{rate * 100:.6f}",
    }

def build_reports(records):
    selected = [record for record in records if record.fund_name == FUND]
    if not selected:
        raise ValueError(f"No cashflows found for {FUND}")

    base_currency = selected[0].base_currency
    fund_series = defaultdict(float)
    local_series = {}
    for record in selected:
        if record.base_currency != base_currency:
            raise ValueError(f"{FUND} has a different base currency at record ID {record.record_id}")
        if record.local_currency not in local_series:
            local_series[record.local_currency] = defaultdict(float)
        # Net same-day cashflows within each currency and use base amounts for the fund total.
        local_series[record.local_currency][record.payment_date] += record.amount_local
        fund_series[record.payment_date] += record.amount_base

    returns = [irr_row("fund", base_currency, annual_irr(fund_series))]
    nav_rows = []
    trades = []
    for currency in sorted(local_series):
        series = local_series[currency]
        rate = annual_irr(series)
        returns.append(irr_row("currency", currency, rate))

        schedule, forwards = currency_schedule(series, rate, currency, base_currency)
        nav_rows.extend(schedule)
        trades.extend(forwards)
    return returns, nav_rows, trades


def write_csv(path, fieldnames, rows):
    with path.open("w", encoding="utf-8", newline="") as output:
        writer = csv.DictWriter(output, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def main():
    project_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Calculate Fund I's returns, local NAVs and quarterly FX forward notionals."
    )
    parser.add_argument(
        "workbook", nargs="?", type=Path, default=project_dir / "CST_Case_Study_data__1_.xlsx",
        help="Path to the cashflow workbook (defaults to the case-study workbook beside main.py)",
    )
    parser.add_argument("--output-dir", type=Path, default=project_dir / "outputs")
    args = parser.parse_args()

    try:
        records = load_cashflows(args.workbook)
    except (ValueError, OSError, BadZipFile, InvalidFileException) as error:
        parser.exit(1, f"Could not read {args.workbook}: {error}\n")

    try:
        returns, nav_rows, trades = build_reports(records)
    except ValueError as error:
        parser.exit(1, f"Could not calculate {FUND} reports: {error}\n")

    try:
        args.output_dir.mkdir(parents=True, exist_ok=True)
        write_csv(args.output_dir / "irr.csv", returns[0].keys(), returns)
        write_csv(args.output_dir / "nav.csv", nav_rows[0].keys(), nav_rows)
        write_csv(args.output_dir / "forwards.csv", TRADE_FIELDS, trades)
    except OSError as error:
        parser.exit(1, f"Could not write reports in {args.output_dir}: {error}\n")

    print(f"Validated {len(records)} cashflows. {FUND} results in {args.output_dir.resolve()}")
    for row in returns:
        print(f"  {row['scope']} ({row['currency']}): {row['annual_irr_percent']}%")
    print(f"{len(nav_rows)} NAV rows and {len(trades)} proposed forwards.")


if __name__ == "__main__":
    main()
