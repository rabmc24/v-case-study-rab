import csv
import subprocess
import sys
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

import pytest
from openpyxl import Workbook

from main import annual_irr, currency_schedule, hedge_dates, load_cashflows


@pytest.fixture
def workbook_dir():
    with TemporaryDirectory() as directory:
        yield Path(directory)


def write_workbook(path, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ID", "Fund Name", "Date", "Cashflow Type", "Local Currency",
                  "Cashflow Amount Local", "Cashflow Amount Base", "Base Currency"])
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    workbook.close()


def run_reports(workbook, output_dir):
    script = Path(__file__).resolve().parents[1] / "main.py"
    subprocess.run([sys.executable, script, workbook, "--output-dir", output_dir], check=True)


def read_report(path):
    with path.open(newline="", encoding="utf-8") as file:
        return list(csv.DictReader(file))



# ------ TESTS ------



def test_one_year_return():
    cashflows = {date(2025, 9, 30): -100, date(2026, 9, 30): 110}
    assert annual_irr(cashflows) == pytest.approx(0.10)


def test_hedge_uses_exposure_after_interest_is_paid():
    start = date(2025, 3, 31)
    interest_date = date(2026, 3, 31)
    maturity = date(2027, 3, 31)
    cashflows = {start: -100, interest_date: 10, maturity: 110}

    nav, trades = currency_schedule(cashflows, 0.10, "GBP", "EUR")
    valuation = next(row for row in nav if row["valuation_date"] == interest_date)
    hedge = next(trade for trade in trades if trade["trade_date"] == interest_date)

    assert valuation["reported_nav"] == "110.00"
    assert valuation["post_payment_exposure"] == "100.00"
    assert hedge["notional_amount"] == "100.00"
    assert (hedge["sell_currency"], hedge["buy_currency"]) == ("GBP", "EUR")
    assert nav[-1]["post_payment_exposure"] == "0.00"


def test_short_month_and_partial_final_quarter():
    assert hedge_dates(date(2025, 11, 29), date(2026, 6, 5)) == [
        date(2025, 11, 29), date(2026, 2, 28), date(2026, 5, 29), date(2026, 6, 5),
    ]


def test_reports_for_a_mixed_currency_fund(workbook_dir):
    start, end = date(2025, 9, 30), date(2026, 9, 30)
    workbook = workbook_dir / "loans.xlsx"
    write_workbook(workbook, [
        [1, "Fund I", start, "Investment", "GPB", -100, -120, "EUR"],
        [2, "Fund I", "30/09/2026`", "Interest", "GBP", 10, 12, "EUR"],
        [3, "Fund I", end, "Principal Repayment", "GBP", 100, 132, "EUR"],
        [4, "Fund I", start, "Investment", "EUR", -80, -80, "EUR"],
        [5, "Fund I", end, "Interest", "EUR", 4, 4, "EUR"],
        [6, "Fund I", end, "Principal Repayment", "EUR", 80, 80, "EUR"],
        [7, "Fund II", end, "Interest", "USD", 50, 40, "EUR"],
    ])
    run_reports(workbook, workbook_dir)

    returns = read_report(workbook_dir / "irr.csv")
    rates = {(row["scope"], row["currency"]): float(row["annual_irr_percent"]) for row in returns}
    # The fund lends EUR 200 in total and receives EUR 228 a year later.
    assert rates == {("fund", "EUR"): 14, ("currency", "EUR"): 5, ("currency", "GBP"): 10}

    nav = read_report(workbook_dir / "nav.csv")
    gbp = [row for row in nav if row["currency"] == "GBP"]
    assert [row["valuation_date"] for row in gbp] == [
        "2025-09-30", "2025-12-31", "2026-03-31", "2026-06-30", "2026-09-30",
    ]
    assert gbp[0]["reported_nav"] == "0.00"
    assert gbp[-1]["reported_nav"] == "110.00"

    trades = read_report(workbook_dir / "forwards.csv")
    assert len(trades) == 4
    assert {row["sell_currency"] for row in trades} == {"GBP"}
    assert trades[0]["notional_amount"] == "100.00"
    assert trades[-1]["delivery_date"] == "2026-09-30"


def test_eur_only_fund_writes_a_forwards_header(workbook_dir):
    workbook = workbook_dir / "euros.xlsx"
    write_workbook(workbook, [
        [1, "Fund I", date(2025, 9, 30), "Investment", "EUR", -100, -100, "EUR"],
        [2, "Fund I", date(2026, 9, 30), "Principal Repayment", "EUR", 100, 100, "EUR"],
    ])
    run_reports(workbook, workbook_dir)

    with (workbook_dir / "forwards.csv").open(newline="", encoding="utf-8") as file:
        reader = csv.DictReader(file)
        assert "notional_amount" in reader.fieldnames
        assert list(reader) == []


def test_duplicate_id_identifies_the_excel_row(workbook_dir):
    workbook = workbook_dir / "duplicate.xlsx"
    payment = [1, "Fund I", date(2025, 9, 30), "Investment", "GBP", -100, -120, "EUR"]
    write_workbook(workbook, [payment, payment])

    with pytest.raises(ValueError, match="Excel row 3: duplicate record ID 1"):
        load_cashflows(workbook)
