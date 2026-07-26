# InternGrow Stock Portfolio Tracker

A real-time stock portfolio tracker built for the **InternGrow Python Programming Track** (Task 2).

## What it does

- Reads your stock holdings (ticker + quantity) from `portfolio.csv`, or asks you to enter them interactively if the file doesn't exist
- Fetches **live market prices** for each stock using the `yfinance` library
- Calculates the current value of each holding and its percentage allocation of your total portfolio
- Prints a clean summary table to the console
- Exports the results to an Excel file (`portfolio_report.xlsx`) with two sheets:
  - **Summary** — a snapshot of your current holdings (overwritten each run)
  - **History** — a running log of your total portfolio value, with a new row added every time you run the script

## Requirements

- Python 3.8+
- Libraries: `yfinance`, `pandas`, `openpyxl`

## Setup

```bash
pip install yfinance pandas openpyxl
```

## Usage

```bash
python3 portfolio_tracker.py
```

**First run:** if no `portfolio.csv` exists, you'll be prompted to enter tickers and quantities one at a time (type `done` when finished). You'll then be asked if you want to save this as `portfolio.csv` for next time.

**Later runs:** the script automatically loads `portfolio.csv` if it's present, so you won't need to re-enter your holdings.

## Sample portfolio.csv

A sample file is included in this repo so you can try the script immediately:

```csv
ticker,quantity
AAPL,10
MSFT,5
GOOGL,2
TSLA,3
```

Feel free to edit it with your own tickers and quantities.

## Example output

```
=======================================================
  PORTFOLIO SUMMARY
=======================================================
Ticker       Qty       Price         Value   Alloc %
-------------------------------------------------------
AAPL       10.00      200.00       2000.00    46.51%
MSFT        5.00      400.00       2000.00    46.51%
GOOGL       2.00      150.00        300.00     6.98%
-------------------------------------------------------
TOTAL                              4300.00
=======================================================

Report saved to portfolio_report.xlsx (Summary + History sheets updated).
```

## Notes

- If a ticker can't be found or the market data is unavailable, that ticker is skipped with a warning instead of crashing the program.
- Prices are pulled from the most recent daily close via `yfinance`.
- Run the script on different days to see the History sheet build up a real log of portfolio value over time.

---
Built as part of the InternGrow Python Programming Track internship.