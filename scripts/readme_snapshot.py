"""Print the numbers of the README "At a glance" table from the CSV files.

Run from the repository root:
    python scripts/readme_snapshot.py

Everything is computed from data/portfolio (performance log, holdings, APTimum report),
so the table can be refreshed without typing figures by hand. The ranking line is not in
the data files and stays manual.
"""
from pathlib import Path

import pandas as pd

PORT = Path(__file__).resolve().parents[1] / "data" / "portfolio"


def main():
    p = pd.read_csv(PORT / "performance_log.csv", parse_dates=["date"]).sort_values("date")
    p = p.set_index("date")
    v, c = p["portfolio_value_eur"], p["cac40_close"]
    last = p.index[-1]
    # previous Friday close = last logged day before the Monday of the latest week
    monday = last - pd.Timedelta(days=last.weekday())
    prev = p[p.index < monday].iloc[-1]
    start_v, start_c = v.iloc[0], c.iloc[0]
    h = pd.read_csv(PORT / "holdings.csv")
    h["value"] = h["shares"] * h["last_price"]
    lines = h[h["ticker"] != "CASH"].copy()
    lines["w"] = lines["value"] / h["value"].sum()
    r_all = pd.read_csv(PORT / "risk_aptimum.csv")
    # latest value of each measure (older reports stay in the file as history)
    r = r_all.sort_values("report_date", kind="stable").groupby("id").tail(1).set_index("id")

    def risk(i, bench=False):
        return r.loc[i, "benchmark" if bench else "portfolio"]

    def when(i):
        return pd.to_datetime(r.loc[i, "report_date"]).strftime("%d/%m")

    print(f"## At a glance ({last:%d/%m/%Y})\n")
    print("| | Portfolio | Reference |\n|---|---|---|")
    print(f"| Value (NextWise) | **€{v.iloc[-1]:,.2f}** | start €{start_v:,.2f} |")
    print(f"| Return since {p.index[0]:%d/%m} | **{v.iloc[-1] / start_v - 1:+.2%}** | CAC 40 {c.iloc[-1] / start_c - 1:+.2%} |")
    wk = f"{monday:%d}–{last:%d/%m}"
    print(f"| Week of {wk} | **{v.iloc[-1] / prev['portfolio_value_eur'] - 1:+.2%}** | CAC 40 {c.iloc[-1] / prev['cac40_close'] - 1:+.2%} |")
    print(f"| Ex-ante volatility (APTimum, {when('vol')}) | **{risk('vol'):.1%}** | benchmark {risk('vol', True):.1%} |")
    print(f"| Beta (APTimum, {when('beta')}) | **{risk('beta'):.2f}** | 1.00 |")
    print(f"| HHI (APTimum, {when('hhi')}, every fund looked through) | **{risk('hhi'):.1%}** | benchmark {risk('hhi', True):.1%} |")
    print(f"| Covid-2020 stress scenario (APTimum, {when('s_covid')}) | **{risk('s_covid'):.1%}** | benchmark {risk('s_covid', True):.1%} |")
    print(f"| Lines | {len(lines)} ({(lines['type'] == 'Stock').sum()} stocks, {(lines['type'] == 'ETF').sum()} ETFs) | |")
    print(f"\nLargest line: {lines.loc[lines['w'].idxmax(), 'name']} {lines['w'].max():.1%}; "
          f"sum of lines above 5%: {lines.loc[lines['w'] > 0.05, 'w'].sum():.1%}")


if __name__ == "__main__":
    main()
