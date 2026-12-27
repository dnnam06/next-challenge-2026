"""Consistency checks on the portfolio data files."""
from pathlib import Path

import pandas as pd

DATA = Path(__file__).resolve().parents[1] / "data" / "portfolio"


def holdings():
    h = pd.read_csv(DATA / "holdings.csv")
    h["value"] = h["shares"] * h["last_price"]
    h["weight"] = h["value"] / h["value"].sum()
    return h


def test_holdings_columns_and_values():
    h = holdings()
    assert {"ticker", "shares", "avg_cost", "last_price", "sector", "role"} <= set(h.columns)
    assert h["ticker"].is_unique
    assert (h["shares"] > 0).all() and (h["last_price"] > 0).all()


def test_contest_rules():
    lines = holdings().query("ticker != 'CASH'")
    assert lines["weight"].max() <= 0.10, "a line is above the 10% limit"
    assert lines.loc[lines["weight"] > 0.05, "weight"].sum() <= 0.40, "UCITS 5/10/40 breached"
    assert len(lines) >= 20, "fewer than 20 lines"


def test_performance_log():
    p = pd.read_csv(DATA / "performance_log.csv", parse_dates=["date"])
    assert p["date"].is_monotonic_increasing and p["date"].is_unique
    assert (p["portfolio_value_eur"] > 0).all() and (p["cac40_close"] > 0).all()
    assert abs(p["portfolio_value_eur"].iloc[0] - 50945.71) < 0.01


def test_holdings_priced_at_last_log_date():
    """Holdings prices and the performance log must be updated together (same last date)."""
    h = pd.read_csv(DATA / "holdings.csv")
    p = pd.read_csv(DATA / "performance_log.csv", parse_dates=["date"])
    assert pd.to_datetime(h["price_date"]).max() == p["date"].max(), "holdings and performance log are not on the same date"


def test_holdings_value_matches_last_log_value():
    """Holdings (shares x price + cash) must reproduce the last NextWise value in the log."""
    h = holdings()
    p = pd.read_csv(DATA / "performance_log.csv")
    assert abs(h["value"].sum() - p["portfolio_value_eur"].iloc[-1]) < 1.0


def test_holdings_match_transactions():
    t = pd.read_csv(DATA / "transactions.csv")
    t["ticker"] = t["ticker"].str.replace(".PA", "", regex=False)
    sign = t["side"].map({"Buy": 1, "Free": 1, "Sell": -1}).fillna(0)
    net = (sign * t["quantity"]).groupby(t["ticker"]).sum()
    h = holdings().query("ticker != 'CASH'").set_index("ticker")["shares"]
    for ticker, shares in h.items():
        assert net.get(ticker, 0) == shares, f"{ticker}: transactions give {net.get(ticker, 0)}, holdings {shares}"


def test_risk_report():
    r = pd.read_csv(DATA / "risk_aptimum.csv")
    assert {"report_date", "id", "measure", "portfolio", "benchmark", "format"} <= set(r.columns)
    assert "beta" in set(r["id"])


def test_risk_report_latest_is_complete():
    r = pd.read_csv(DATA / "risk_aptimum.csv")
    full = r[r["id"] == "vol"]["report_date"].max()   # latest full APTimum report
    assert full == "2026-12-24"
    latest = r[r["report_date"] == full].set_index("id")
    assert {"vol", "beta", "hhi", "neff", "nsec"} <= set(latest.index)
    assert latest.loc["hhi", "portfolio"] > latest.loc["hhi", "benchmark"]
