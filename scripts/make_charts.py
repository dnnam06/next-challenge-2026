"""
Build the README charts from the portfolio CSV files.

Run from the repository root:
    python scripts/make_charts.py

Output:
    docs/img/performance.png   portfolio vs CAC 40, base 100
    docs/img/allocation.png    weights by role
"""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "portfolio"
OUT = ROOT / "docs" / "img"
BLUE, ORANGE, GREY, INK = "#2a78d6", "#eb6834", "#9a9893", "#222222"


def style(ax):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color("#cccccc")
    ax.spines["bottom"].set_color("#cccccc")
    ax.tick_params(colors="#555555", labelsize=9)
    ax.grid(axis="y", color="#eeeeee")


def performance_chart():
    p = pd.read_csv(DATA / "performance_log.csv", parse_dates=["date"]).sort_values("date")
    port = p["portfolio_value_eur"] / p["portfolio_value_eur"].iloc[0] * 100
    cac = p["cac40_close"] / p["cac40_close"].iloc[0] * 100

    fig, ax = plt.subplots(figsize=(9, 4.2), dpi=200)
    ax.axhline(100, color=GREY, lw=1, ls=":")
    ax.plot(p["date"], port, color=BLUE, lw=2.2, marker="o", ms=3, label="My portfolio")
    ax.plot(p["date"], cac, color=ORANGE, lw=2.2, marker="o", ms=3, label="CAC 40")
    hi_port = port.iloc[-1] >= cac.iloc[-1]
    for s, c, dy in ((port, BLUE, 8 if hi_port else -14), (cac, ORANGE, -14 if hi_port else 8)):
        ax.annotate(f"{s.iloc[-1]:.1f}", (p["date"].iloc[-1], s.iloc[-1]), xytext=(6, dy),
                    textcoords="offset points", color=c, fontsize=9, fontweight="bold")
    style(ax)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
    ax.set_xlim(p["date"].iloc[0] - pd.Timedelta(days=1), p["date"].iloc[-1] + pd.Timedelta(days=4))
    ax.legend(frameon=False, loc="upper left", fontsize=9)
    fig.text(0.01, 0.95, "Portfolio vs CAC 40 (base 100 = 5 Oct 2026)", fontsize=12,
             fontweight="bold", color=INK)
    fig.text(0.01, 0.89, f"NextWise account value and CAC 40 close, last update "
             f"{p['date'].iloc[-1]:%d %b %Y}", fontsize=9, color="#666666")
    fig.tight_layout(rect=(0, 0, 1, 0.86))
    fig.savefig(OUT / "performance.png", facecolor="white")
    plt.close(fig)


def allocation_chart():
    h = pd.read_csv(DATA / "holdings.csv")
    h["value"] = h["shares"] * h["last_price"]
    g = (h.groupby("role")["value"].sum() / h["value"].sum()).sort_values()
    fig, ax = plt.subplots(figsize=(9, 3.4), dpi=200)
    ax.set_axisbelow(True)
    ax.barh(g.index, g.values, color=BLUE, height=0.6)
    for i, v in enumerate(g.values):
        ax.text(v + 0.005, i, f"{v:.1%}", va="center", fontsize=9, color=INK)
    style(ax)
    ax.grid(axis="x", color="#eeeeee")
    ax.grid(axis="y", visible=False)
    ax.set_xlim(0, g.max() * 1.2)
    ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    fig.text(0.01, 0.93, "Allocation by role", fontsize=12, fontweight="bold", color=INK)
    fig.tight_layout(rect=(0, 0, 1, 0.9))
    fig.savefig(OUT / "allocation.png", facecolor="white")
    plt.close(fig)


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    performance_chart()
    allocation_chart()
    print("charts written to", OUT)
