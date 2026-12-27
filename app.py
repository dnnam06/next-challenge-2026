"""
Next Challenge 2026-27 — portfolio dashboard (Streamlit).

Run from the repository root:
    pip install -r requirements.txt
    streamlit run app.py

Data it reads (all plain CSV, edit them on GitHub):
    data/portfolio/holdings.csv         one row per line held (+ a CASH row)
    data/portfolio/performance_log.csv  NextWise value and CAC 40 close at each update
    data/portfolio/transactions.csv     every executed order
    data/prices/<TICKER>.csv            daily closes, used for the risk measures
"""
import hashlib
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

ROOT = Path(__file__).parent
DATA = ROOT / "data"
BLUE, ORANGE = "#2a78d6", "#eb6834"      # portfolio, CAC 40
RISK_FREE = 0.02                         # annual risk-free rate used in the Sharpe ratio
START_VALUE = 50_945.71                  # €50,000 cash + free shares at grant value

st.set_page_config(page_title="Next Challenge Portfolio", page_icon="📈", layout="wide")


# ---------------------------------------------------------------- data loading
def data_version() -> str:
    """Fingerprint of the CSV files. The cached loaders take it as an argument, so new data is read at once."""
    digest = hashlib.md5()
    for f in sorted(DATA.rglob("*.csv")):
        digest.update(f.name.encode() + f.read_bytes())
    return digest.hexdigest()


@st.cache_data(max_entries=2)
def load_holdings(version: str) -> pd.DataFrame:
    h = pd.read_csv(DATA / "portfolio" / "holdings.csv")
    h["value"] = h["shares"] * h["last_price"]
    h["cost"] = h["shares"] * h["avg_cost"]
    h["gain_eur"] = h["value"] - h["cost"]
    h["gain_pct"] = np.where(h["cost"] > 0, h["value"] / h["cost"] - 1, 0.0)
    h["weight"] = h["value"] / h["value"].sum()
    return h


@st.cache_data(max_entries=2)
def load_performance(version: str) -> pd.DataFrame:
    p = pd.read_csv(DATA / "portfolio" / "performance_log.csv", parse_dates=["date"])
    p = p.sort_values("date").reset_index(drop=True)
    p["portfolio_base100"] = p["portfolio_value_eur"] / p["portfolio_value_eur"].iloc[0] * 100
    p["cac40_base100"] = p["cac40_close"] / p["cac40_close"].iloc[0] * 100
    return p


@st.cache_data(max_entries=2)
def load_transactions(version: str) -> pd.DataFrame:
    t = pd.read_csv(DATA / "portfolio" / "transactions.csv", parse_dates=["date"])
    t["ticker"] = t["ticker"].str.replace(".PA", "", regex=False)
    t["amount"] = t["quantity"] * t["price"]
    return t.sort_values("date", ascending=False)


@st.cache_data(max_entries=2)
def load_prices(tickers: tuple, version: str) -> pd.DataFrame:
    """Daily closes for the given tickers and the CAC 40, one column each."""
    series = {}
    for tk in tickers + ("CAC40",):
        f = DATA / "prices" / f"{tk}.csv"
        if f.exists():
            s = pd.read_csv(f, parse_dates=["date"]).set_index("date")["close"]
            series[tk] = s
    return pd.DataFrame(series).sort_index().ffill()


# ---------------------------------------------------------------- calculations
def risk_measures(h: pd.DataFrame, prices: pd.DataFrame) -> pd.DataFrame:
    """Pro-forma risk: today's weights applied to the historical daily returns."""
    lines = h[h["ticker"] != "CASH"]
    rets = prices.pct_change().dropna(how="all")
    have = [t for t in lines["ticker"] if t in rets]
    w = lines.set_index("ticker").loc[have, "weight"]          # cash earns 0
    port = (rets[have].fillna(0) * w).sum(axis=1)
    mkt = rets["CAC40"]

    def stats(r):
        vol = r.std() * np.sqrt(252)
        ann = (1 + r).prod() ** (252 / len(r)) - 1
        curve = (1 + r).cumprod()
        mdd = (curve / curve.cummax() - 1).min()
        return vol, (ann - RISK_FREE) / vol, mdd

    pv, ps, pdd = stats(port)
    mv, ms, mdd = stats(mkt)
    beta = np.cov(port, mkt)[0, 1] / mkt.var()
    var95 = -np.percentile(port, 5) * h["value"].sum()
    w_all = h["weight"]
    vols = rets[have].std() * np.sqrt(252)
    div_ratio = (w * vols).sum() / pv
    corr = rets[have].corr().values
    avg_corr = corr[np.triu_indices_from(corr, 1)].mean()

    rows = [
        ("Volatility (annualised)", f"{pv:.1%}", f"{mv:.1%}"),
        ("Sharpe ratio", f"{ps:.2f}", f"{ms:.2f}"),
        ("Beta vs CAC 40", f"{beta:.2f}", "1.00"),
        ("Maximum drawdown", f"{pdd:.1%}", f"{mdd:.1%}"),
        ("1-day VaR 95% (€)", f"€{var95:,.0f}", ""),
        ("Diversification ratio", f"{div_ratio:.2f}", ""),
        ("Average correlation between lines", f"{avg_corr:.2f}", ""),
        ("HHI (concentration)", f"{(w_all ** 2).sum():.4f}", ""),
    ]
    return pd.DataFrame(rows, columns=["Measure", "Portfolio", "CAC 40"])


def rule_checks(h: pd.DataFrame) -> pd.DataFrame:
    lines = h[h["ticker"] != "CASH"]
    largest = lines["weight"].max()
    over5 = lines.loc[lines["weight"] > 0.05, "weight"].sum()
    return pd.DataFrame(
        [
            ("Largest line ≤ 10%", f"{largest:.1%}", "✅" if largest <= 0.10 else "❌"),
            ("Sum of lines above 5% ≤ 40%", f"{over5:.1%}", "✅" if over5 <= 0.40 else "❌"),
            ("Number of lines", f"{len(lines)}", "✅" if len(lines) >= 20 else "⚠️"),
        ],
        columns=["Rule", "Now", "OK"],
    )


def cumulative_table(p: pd.DataFrame) -> pd.DataFrame:
    last, prev = p.iloc[-1], p.iloc[-2]
    monday = last["date"] - pd.Timedelta(days=last["date"].weekday())
    week_ref = p[p["date"] < monday]                       # last update of the previous week
    week_ref = week_ref.iloc[-1] if len(week_ref) else p.iloc[0]
    first = p.iloc[0]

    def ch(col, ref):
        return last[col] / ref[col] - 1

    out = pd.DataFrame(
        {
            "Last update": [ch("portfolio_value_eur", prev), ch("cac40_close", prev)],
            "This week": [ch("portfolio_value_eur", week_ref), ch("cac40_close", week_ref)],
            "Since start": [ch("portfolio_value_eur", first), ch("cac40_close", first)],
        },
        index=["My portfolio", "CAC 40"],
    )
    out.loc["Difference"] = out.loc["My portfolio"] - out.loc["CAC 40"]
    return out


# ---------------------------------------------------------------- page
version = data_version()
h = load_holdings(version)
perf = load_performance(version)
tx = load_transactions(version)
prices = load_prices(tuple(h.loc[h["ticker"] != "CASH", "ticker"]), version)
cum = cumulative_table(perf)
last = perf.iloc[-1]

st.title("Next Challenge Portfolio")
st.caption(
    f"NextWise Next Challenge 2026–27 · Euronext · last update "
    f"{last['date']:%d %b %Y} · holdings priced at {h['price_date'].iloc[0]}"
)

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Portfolio value", f"€{last['portfolio_value_eur']:,.2f}",
          f"{cum.loc['My portfolio', 'Last update']:+.2%} since last update")
c2.metric("Since start", f"{cum.loc['My portfolio', 'Since start']:+.2%}",
          f"CAC 40 {cum.loc['CAC 40', 'Since start']:+.2%}", delta_color="off")
c3.metric("Versus CAC 40", f"{cum.loc['Difference', 'Since start'] * 100:+.2f} pt")
c4.metric("Lines", f"{(h['ticker'] != 'CASH').sum()}")
c5.metric("Cash", f"€{h.loc[h['ticker'] == 'CASH', 'value'].sum():,.2f}",
          f"{h.loc[h['ticker'] == 'CASH', 'weight'].sum():.1%} of portfolio", delta_color="off")

left, right = st.columns([3, 2])
with left:
    st.subheader("Performance vs CAC 40 (base 100)")
    fig = go.Figure()
    fig.add_hline(y=100, line_dash="dot", line_color="#9a9893")
    for col, name, color in [("portfolio_base100", "My portfolio", BLUE),
                             ("cac40_base100", "CAC 40", ORANGE)]:
        fig.add_trace(go.Scatter(x=perf["date"], y=perf[col], name=name, mode="lines+markers",
                                 line=dict(color=color, width=2),
                                 hovertemplate="%{x|%d %b}: %{y:.2f}<extra>" + name + "</extra>"))
    fig.update_layout(height=340, margin=dict(l=10, r=10, t=10, b=10),
                      legend=dict(orientation="h", y=1.08), hovermode="x unified")
    st.plotly_chart(fig, width="stretch")
with right:
    st.subheader("Cumulative performance")
    st.dataframe(cum.style.format("{:+.2%}").map(
        lambda v: f"color: {'#1f8a4c' if v > 0 else '#c0392b' if v < 0 else 'inherit'}"),
        width="stretch")
    st.caption("Cumulative, not annualised. “This week” compares with the last update of the previous week.")
    st.subheader("Contest rules")
    st.dataframe(rule_checks(h), hide_index=True, width="stretch")

tab_h, tab_t, tab_r, tab_a = st.tabs(["Holdings", "Transactions", "Risk measures", "Allocation"])

with tab_h:
    show = h[["name", "ticker", "exchange", "sector", "shares", "last_price", "avg_cost",
              "value", "weight", "gain_eur", "gain_pct"]].sort_values("value", ascending=False)
    st.dataframe(
        show, hide_index=True, width="stretch", height=760,
        column_config={
            "name": "Holding", "ticker": "Ticker", "exchange": "Exchange", "sector": "Sector",
            "shares": st.column_config.NumberColumn("Shares", format="%d"),
            "last_price": st.column_config.NumberColumn("Price (€)", format="%.2f"),
            "avg_cost": st.column_config.NumberColumn("Cost (€)", format="%.2f"),
            "value": st.column_config.NumberColumn("Value (€)", format="%.2f"),
            "weight": st.column_config.ProgressColumn("Weight", format="percent", min_value=0, max_value=0.10),
            "gain_eur": st.column_config.NumberColumn("Gain / loss (€)", format="%+.2f"),
            "gain_pct": st.column_config.NumberColumn("Gain / loss", format="percent"),
        },
    )
    st.caption("Weight bar is scaled to the 10% contest limit. Free shares are counted at their grant value.")

with tab_t:
    st.dataframe(tx, hide_index=True, width="stretch", height=600,
                 column_config={"date": st.column_config.DateColumn("Date", format="DD/MM/YYYY"),
                                "price": st.column_config.NumberColumn("Price (€)", format="%.2f"),
                                "amount": st.column_config.NumberColumn("Amount (€)", format="%.2f")})

with tab_r:
    apt_file = DATA / "portfolio" / "risk_aptimum.csv"
    if apt_file.exists():
        apt = pd.read_csv(apt_file)
        # latest value of each measure; older reports stay in the file as history
        order = apt.drop_duplicates("id")["id"]
        apt = (apt.sort_values("report_date", kind="stable").groupby("id").tail(1)
               .set_index("id").loc[order].reset_index())

        def fmt(v, f):
            if pd.isna(v):
                return ""
            return f"{v:.1%}" if f == "pct" else f"{int(v):,}" if f == "int" else f"{v:.2f}"

        apt["Portfolio"] = [fmt(v, f) for v, f in zip(apt["portfolio"], apt["format"])]
        apt["Benchmark"] = [fmt(v, f) for v, f in zip(apt["benchmark"], apt["format"])]
        st.subheader("Official risk report (APTimum)")
        apt["As of"] = pd.to_datetime(apt["report_date"]).dt.strftime("%d/%m")
        st.dataframe(apt[["measure", "Portfolio", "Benchmark", "As of"]].rename(columns={"measure": "Measure"}),
                     hide_index=True, width="stretch")
        dates = ", ".join(sorted(apt["report_date"].unique(), reverse=True))
        st.caption(f"Source: APTimum market risk reports provided by NextWise (latest value of each measure; "
                   f"report dates: {dates}). HHI was 3.7–3.8% on 30/11 and 18/12 and 2.3% from "
                   "21/12, after the rebalancing; the reports since then also look through bond funds, so part of the drop "
                   "is a change of method. The 14/12 figure (5.2%) counted each ETF as one line and is an outlier. "
                   "Benchmark = the contest's pooled composition of risky assets. "
                   "Realised beta is measured on the portfolio's own NextWise values against the CAC 40.")
    with st.expander("Pro-forma estimate from historical prices (own calculation)"):
        st.dataframe(risk_measures(h, prices), hide_index=True, width="stretch")
        st.caption(f"Current weights applied to daily closes "
                   f"{prices.index.min():%d/%m/%Y}–{prices.index.max():%d/%m/%Y}. Lines without price history "
                   f"and cash earn 0, so this understates risk. Sharpe uses a {RISK_FREE:.0%} risk-free rate.")

with tab_a:
    a1, a2 = st.columns(2)
    for col, by, title in [(a1, "role", "By role"), (a2, "exposure", "By exposure to France")]:
        g = h.groupby(by)["weight"].sum().sort_values()
        fig = go.Figure(go.Bar(x=g.values, y=g.index, orientation="h", marker_color=BLUE,
                               text=[f"{v:.1%}" for v in g.values], textposition="outside"))
        fig.update_layout(title=title, height=320, margin=dict(l=10, r=40, t=40, b=10),
                          xaxis=dict(tickformat=".0%", range=[0, g.max() * 1.25]))
        col.plotly_chart(fig, width="stretch")

st.divider()
st.caption("Educational project in a simulated competition — not investment advice. "
           "Prices: Euronext Live. Source code: this repository.")
