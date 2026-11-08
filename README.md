# Next Challenge 2026–2027 — Portfolio & Risk Analysis

Personal project for the **NextWise Next Challenge** (student virtual stock-market competition, Euronext, 05/10/2026 → 09/04/2027, €50,000 virtual capital).

## Objective
Build and manage a diversified, low-risk equity portfolio that scores well on the contest's quantitative criteria
(gross performance, Sharpe ratio, HHI, line & sector diversification, diversification ratio, UCITS 5/10/40 rule).

## Method
1. **Universe analysis** – daily Euronext closes for the 40 CAC 40 constituents (Jan–Sep 2026): return, volatility, beta, drawdown, correlation.
2. **Allocation tests** – equal weight, inverse volatility, minimum variance, maximum Sharpe; in-sample vs out-of-sample (fit Jan–Jun, test Jul–Sep).
3. **Portfolio construction** – minimum-variance stock selection + world / Europe equity ETFs + euro government bond ETF; 4 lines at ~9% and 13 lines at ~4.5% to respect UCITS 5/10/40.
4. **Live tracking** – transactions log, weights, rule checks, rebalancing signals, performance log.
5. **Review vs alternatives** – actual portfolio compared with minimum-variance and equal-weight versions; 6-month outlook from CAPM + analyst consensus targets (`excel/05_Actual_Portfolio_Risk_Analysis.xlsx`).

## Repository structure
| Path | Content |
|---|---|
| `data/prices/` | Daily closing prices (CSV, Euronext, corporate-action adjusted, not dividend-adjusted) |
| `data/portfolio/transactions.csv` | Executed orders (Buy / Sell / Free shares) |
| `data/portfolio/holdings.csv` | Current lines: shares, average cost, last price, sector, role |
| `data/portfolio/performance_log.csv` | Portfolio value vs CAC 40 at each review |
| `app.py` | Streamlit dashboard built from the files above |
| `excel/` | Analysis workbooks (formula-driven) |
| `scripts/` | Python scripts that rebuild the workbooks (`openpyxl`, `pandas`, `numpy`, `scipy`) |
| `journal/` | Decision log — one file per review, written by me |

## Reproduce
```bash
pip install -r requirements.txt
python scripts/build_cac40_analysis.py      # run from the repository root
python scripts/build_actual_portfolio_analysis.py   # risk analysis + forward outlook of the actual portfolio
```

## Live dashboard (Streamlit)
`app.py` turns the CSV files into an interactive dashboard: account value, performance vs CAC 40 (base 100),
cumulative performance, contest-rule checks, holdings, transactions, risk measures and allocation.
```bash
pip install -r requirements.txt
streamlit run app.py
```
To update it, edit `data/portfolio/performance_log.csv` (one row per NextWise value) and `data/portfolio/holdings.csv`
(shares, average cost, last price). The page recalculates everything else.

## Status (06/11/2026)
NextWise value €52,134.15 (+2.33% vs start incl. free shares) vs CAC 40 +3.71% since 05/10.
23 lines (18 stocks, 5 ETFs), all contest rules satisfied (largest line 9.2%, Σ lines >5% ≈ 23%).
October ranking: 30th in Next Challenge (16.71 pts), 34th in Trading Euronext.
Week of 2–6/11: trimmed the two largest stocks into world and emerging-market ETFs, replaced the money-market ETF with short euro government bonds, switched half of Crédit Agricole to KBC and half of Michelin to Wolters Kluwer. HHI (look-through) 4.8% → 4.0%.
See `excel/03_Live_Tracker.xlsx` and `journal/2026-11-07.md`.

## Disclaimer
Educational project in a simulated competition — not investment advice.
Price data: Euronext Live (live.euronext.com).
