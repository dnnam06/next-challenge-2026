"""
Record one day of the NextWise portfolio in a single command.

Run from the repository root:
    python scripts/update_day.py --date 2026-11-23 --value 51234.56 --cac 7950.12 \
        --prices prices_2026-11-23.csv [--note "text"] [--cash 60.60]

--prices is a CSV with two columns, ticker,price (closing prices shown on NextWise).
Tickers must match data/portfolio/holdings.csv. Tickers left out keep their last price.

What it does:
  1. updates last_price and price_date in data/portfolio/holdings.csv
  2. appends (or replaces) the row for that date in data/portfolio/performance_log.csv
  3. prints the gap between NextWise and the value implied by the prices, and the contest-rule checks
"""
import argparse
import csv
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
HOLDINGS = ROOT / "data" / "portfolio" / "holdings.csv"
PERF = ROOT / "data" / "portfolio" / "performance_log.csv"


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)


def update_holdings(date, prices, cash=None):
    rows = read_csv(HOLDINGS)
    known = {r["ticker"] for r in rows}
    unknown = set(prices) - known
    if unknown:
        sys.exit(f"Unknown tickers in price file: {sorted(unknown)}")
    for r in rows:
        if r["ticker"] in prices:
            r["last_price"] = f"{prices[r['ticker']]:g}"
        if r["ticker"] == "CASH" and cash is not None:
            r["shares"], r["avg_cost"], r["last_price"] = "1", f"{cash:.2f}", f"{cash:.2f}"
        r["price_date"] = date
    write_csv(HOLDINGS, rows)
    missing = sorted(known - set(prices) - {"CASH"})
    return rows, missing


def update_performance(date, value, cac, note):
    rows = [r for r in read_csv(PERF) if r["date"] != date]
    rows.append({"date": date, "portfolio_value_eur": f"{value:.2f}",
                 "cac40_close": f"{cac:.2f}", "note": note})
    rows.sort(key=lambda r: r["date"])
    write_csv(PERF, rows)
    return rows


def checks(rows):
    vals = {r["ticker"]: float(r["shares"]) * float(r["last_price"]) for r in rows}
    total = sum(vals.values())
    w = {t: v / total for t, v in vals.items() if t != "CASH"}
    largest = max(w, key=w.get)
    over5 = sum(x for x in w.values() if x > 0.05)
    return total, [
        ("Largest line <= 10% (review at 9.8%)", f"{largest} {w[largest]:.2%}", w[largest] <= 0.098),
        ("Sum of lines above 5% <= 40%", f"{over5:.1%}", over5 <= 0.40),
        ("Number of lines >= 20", str(len(w)), len(w) >= 20),
    ]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--date", required=True, help="YYYY-MM-DD")
    ap.add_argument("--value", required=True, type=float, help="NextWise total valuation (EUR)")
    ap.add_argument("--cac", required=True, type=float, help="CAC 40 close")
    ap.add_argument("--prices", type=Path, help="CSV ticker,price")
    ap.add_argument("--cash", type=float, help="cash balance if it changed (EUR)")
    ap.add_argument("--note", default="NextWise value at close")
    a = ap.parse_args()

    prices = {}
    if a.prices:
        prices = {r["ticker"].strip(): float(r["price"]) for r in read_csv(a.prices)}
    rows, missing = update_holdings(a.date, prices, a.cash)
    perf = update_performance(a.date, a.value, a.cac, a.note)

    total, rules = checks(rows)
    first = perf[0]
    print(f"{a.date}: NextWise €{a.value:,.2f} "
          f"({a.value / float(first['portfolio_value_eur']) - 1:+.2%} since start), "
          f"CAC 40 {a.cac / float(first['cac40_close']) - 1:+.2%}")
    print(f"Value implied by prices: €{total:,.2f} (gap {total - a.value:+.2f})")
    if missing:
        print("No new price for:", ", ".join(missing))
    for name, now, ok in rules:
        print(f"  {'OK ' if ok else '!! '} {name}: {now}")


if __name__ == "__main__":
    main()
