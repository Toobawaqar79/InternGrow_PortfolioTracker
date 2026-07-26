import os
from datetime import datetime

import pandas as pd
import yfinance as yf
from openpyxl import load_workbook

PORTFOLIO_FILE = "portfolio.csv"
REPORT_FILE = "portfolio_report.xlsx"


def read_portfolio_from_file(path):
    """Read ticker/quantity pairs from a CSV file."""
    df = pd.read_csv(path)
    df.columns = [c.strip().lower() for c in df.columns]
    portfolio = {}
    for _, row in df.iterrows():
        ticker = str(row["ticker"]).strip().upper()
        quantity = float(row["quantity"])
        portfolio[ticker] = quantity
    return portfolio


def read_portfolio_interactively():
    """Ask the user to type in tickers and quantities one at a time."""
    print("No portfolio.csv found. Let's build your portfolio manually.")
    print("Enter stock ticker and quantity. Type 'done' as the ticker to finish.\n")

    portfolio = {}
    while True:
        ticker = input("Ticker (e.g. AAPL), or 'done' to finish: ").strip().upper()
        if ticker == "DONE":
            break
        if not ticker:
            print("Please enter a ticker symbol.")
            continue

        qty_input = input(f"Quantity of {ticker} you own: ").strip()
        try:
            quantity = float(qty_input)
            if quantity <= 0:
                raise ValueError
        except ValueError:
            print("Please enter a positive number for quantity.")
            continue

        portfolio[ticker] = portfolio.get(ticker, 0) + quantity
        print(f"Added {quantity} shares of {ticker}.\n")

    if portfolio:
        save = input("\nSave this portfolio to portfolio.csv for next time? (y/n): ").strip().lower()
        if save == "y":
            save_portfolio_to_file(portfolio, PORTFOLIO_FILE)
            print(f"Saved to {PORTFOLIO_FILE}.")

    return portfolio


def save_portfolio_to_file(portfolio, path):
    """Save a ticker->quantity dict to a CSV file."""
    df = pd.DataFrame(
        [{"ticker": ticker, "quantity": qty} for ticker, qty in portfolio.items()]
    )
    df.to_csv(path, index=False)


def get_portfolio():
    """Load portfolio from file if present, else ask the user interactively."""
    if os.path.exists(PORTFOLIO_FILE):
        print(f"Found {PORTFOLIO_FILE}, loading portfolio from file...")
        portfolio = read_portfolio_from_file(PORTFOLIO_FILE)
        if not portfolio:
            print("The file was empty, switching to manual entry.\n")
            portfolio = read_portfolio_interactively()
        return portfolio
    else:
        return read_portfolio_interactively()


def fetch_live_prices(tickers):
    """Fetch the latest market price for each ticker using yfinance.
    Returns a dict of ticker -> price. Tickers that fail to fetch are
    skipped with a warning, so one bad ticker doesn't crash the program."""
    prices = {}
    for ticker in tickers:
        try:
            stock = yf.Ticker(ticker)
            data = stock.history(period="1d")
            if data.empty:
                raise ValueError("No price data returned")
            latest_price = data["Close"].iloc[-1]
            prices[ticker] = round(float(latest_price), 2)
        except Exception as error:
            print(f"Warning: could not fetch price for '{ticker}' ({error}). Skipping it.")
    return prices


def build_valuation_table(portfolio, prices):
    """Build a DataFrame with quantity, price, value, and % allocation
    for each holding. Tickers with no price data are excluded."""
    rows = []
    for ticker, quantity in portfolio.items():
        if ticker not in prices:
            continue
        price = prices[ticker]
        value = round(price * quantity, 2)
        rows.append({
            "Ticker": ticker,
            "Quantity": quantity,
            "Price": price,
            "Value": value
        })

    df = pd.DataFrame(rows)
    if df.empty:
        return df

    total_value = df["Value"].sum()
    df["Allocation %"] = round((df["Value"] / total_value) * 100, 2)
    df = df.sort_values("Value", ascending=False).reset_index(drop=True)
    return df


def export_to_excel(valuation_df, total_value, path):
    """Export the portfolio report to Excel:
    - 'Summary' sheet is overwritten with the current snapshot.
    - 'History' sheet gets a new row appended (date + total value),
      building a running log across multiple runs."""
    today = datetime.now().strftime("%Y-%m-%d %H:%M")
    new_history_row = pd.DataFrame([{"Date": today, "Total Portfolio Value": round(total_value, 2)}])

    if os.path.exists(path):
        # Load existing history so we can append to it instead of overwriting.
        try:
            existing_history = pd.read_excel(path, sheet_name="History")
            history_df = pd.concat([existing_history, new_history_row], ignore_index=True)
        except (ValueError, FileNotFoundError):
            history_df = new_history_row
    else:
        history_df = new_history_row

    with pd.ExcelWriter(path, engine="openpyxl", mode="w") as writer:
        valuation_df.to_excel(writer, sheet_name="Summary", index=False)
        history_df.to_excel(writer, sheet_name="History", index=False)

    print(f"\nReport saved to {path} (Summary + History sheets updated).")


def display_summary(df, total_value):
    """Print a clean, readable summary table to the console."""
    print("\n" + "=" * 55)
    print("  PORTFOLIO SUMMARY")
    print("=" * 55)
    print(f"{'Ticker':<8}{'Qty':>8}{'Price':>12}{'Value':>14}{'Alloc %':>10}")
    print("-" * 55)
    for _, row in df.iterrows():
        print(f"{row['Ticker']:<8}{row['Quantity']:>8.2f}"
              f"{row['Price']:>12.2f}{row['Value']:>14.2f}{row['Allocation %']:>9.2f}%")
    print("-" * 55)
    print(f"{'TOTAL':<8}{'':>8}{'':>12}{total_value:>14.2f}")
    print("=" * 55)


def main():
    print("=" * 55)
    print("  REAL-TIME STOCK PORTFOLIO TRACKER")
    print("=" * 55)

    portfolio = get_portfolio()
    if not portfolio:
        print("No holdings entered. Exiting.")
        return

    print("\nFetching live prices...")
    prices = fetch_live_prices(list(portfolio.keys()))

    if not prices:
        print("Could not fetch prices for any ticker. Check your internet connection or ticker symbols.")
        return

    valuation_df = build_valuation_table(portfolio, prices)
    if valuation_df.empty:
        print("No valid holdings to display.")
        return

    total_value = valuation_df["Value"].sum()
    display_summary(valuation_df, total_value)
    export_to_excel(valuation_df, total_value, REPORT_FILE)


if __name__ == "__main__":
    main()