# Fund I cashflow and FX hedge reports

This Python program validates the cashflows in the first worksheet of an Excel workbook, then produces IRR, NAV and proposed forward reports for Fund I. The [outputs](outputs/) directory contains the results from the supplied case-study workbook.

## Run

From the project directory, using Python 3.12 on Windows:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

By default, the script reads `CST_Case_Study_data__1_.xlsx` beside `main.py` and writes the reports to `outputs/` in the same directory. To use a different workbook, pass its path after `main.py`. Relative paths are resolved from your current working directory. Pass `--output-dir "my-results"` to write the reports elsewhere.

On macOS and Linux, use `python3 -m venv .venv` and `.venv/bin/python` for the remaining commands. The workbook needs saved results for any formula-based amounts.

## Reports

| File | Contents |
| --- | --- |
| [irr.csv](outputs/irr.csv) | Annual XIRR for the whole fund in EUR and for each local currency. Cashflows on the same date are summed before calculating each return. |
| [nav.csv](outputs/nav.csv) | Local-currency NAV, signed cashflow on the valuation date and remaining exposure after that payment. Includes all cashflow dates and hedge roll dates. |
| [forwards.csv](outputs/forwards.csv) | Proposed three-month FX trades with direction, trade and delivery dates, and notional in the exposed currency. The file includes a header even when no trade is needed. |

## Calculation assumptions

- Discount each currency's remaining signed cashflows at its own annual XIRR using actual days divided by 365. A payment due on the valuation date enters at full value. The opening signed NAV must reconcile to zero within half a cent.
- Size each forward at 100% of the exposure remaining after that day's cashflow. A positive foreign-currency exposure calls for selling that currency and buying EUR. A negative exposure reverses the direction. The EUR-denominated position needs no FX trade.
- Roll three calendar months from the initial investment date. Preserve month-end for a month-end start and cap the final period at maturity. Market forward rates and EUR settlement amounts would require a dealer quote or pricing inputs.

For example, on 31 December 2025 the GBP NAV is £102,419,859.44, including £2,500,000 due that day. After receipt, the model proposes selling £99,919,859.44 against EUR for delivery on 31 March 2026.

## Input validation

The supplied workbook contains `GPB` in the local currency of record 17 and a trailing backtick on the text date in record 51. The parser handles these specific defects and logs the source row and record ID. Unrecognised currencies, invalid dates, duplicate record IDs and amounts with the wrong sign raise errors.

## Tests

```powershell
.\.venv\Scripts\python.exe -m pytest -q
```

The tests generate their own workbooks and can be run independently of the case-study input.
