# Next Challenge 2026–27 — Portfolio & Risk Management

Personal project for the **NextWise Next Challenge**, a student stock-market competition on Euronext (€50,000 virtual capital, 5 October 2026 → 9 April 2027). I build and manage a low-risk, diversified portfolio, monitor it with daily data and an external risk report, and document every decision.

**Live dashboard:** [zwocbzwotqvknf8clrygvh.streamlit.app](https://zwocbzwotqvknf8clrygvh.streamlit.app/)

![Dashboard](docs/img/dashboard.png)

## At a glance (18/12/2026)

| | Portfolio | Reference |
|---|---|---|
| Value (NextWise) | **€53,783.04** | start €50,945.71 |
| Return since 05/10 | **+5.57%** | CAC 40 +3.90% |
| Week of 14–18/12 | **+0.35%** | CAC 40 −0.92% |
| Ex-ante volatility (APTimum, 14/12) | **8.2%** | benchmark 11.8% |
| Beta (APTimum, 14/12) | **0.50** | 1.00 |
| HHI (APTimum, 14/12, each ETF counted as one line) | **5.2%** | benchmark 1.4% · 3.7% under the 30/11 method |
| Covid-2020 stress scenario (APTimum, 14/12) | **−18.2%** | benchmark −31.0% |
| Ranking (November, final) | Next Challenge 27th · Euronext Trading Game **5th** | |
| Lines | 23 (18 stocks, 5 ETFs) | all contest rules met |

**About HHI.** The two APTimum reports do not count it the same way: the 30/11 report gave 3.7% (effective number of securities 27.3), the 14/12 report 5.2% (19.3) with no trade in between. The jump comes from the method, not from the portfolio. Reconstructing the 30/11 figure line by line is only possible if equity funds are looked through (30 effective names each) and the bond fund counts as one line. Applying the three candidate methods to the 18/12 portfolio gives **5.2%**, **3.8%** and **2.9%** (the last is the method described by NextWise by email on 17/12, with every fund looked through and cash excluded). A rebalancing that lowers HHI under all three methods is being prepared; see `journal/2026-12-19.md`.

![Performance vs CAC 40](docs/img/performance.png)

## Approach in one paragraph
The contest rewards risk-adjusted return and low concentration as much as raw performance, so the portfolio combines low-beta European stocks from many sectors with broad ETFs (world, Europe, emerging markets) and a short-dated government bond ETF. Every trade must pass three checks (a concrete reason, the information read, a defined destination for the money), and a five-indicator scenario table, reviewed every weekday morning, says in advance what to do when bond yields, oil, AI stocks, volatility or inflation cross a threshold. Details: [`docs/methodology.md`](docs/methodology.md).

## What this project shows
- **Portfolio construction**: minimum-variance and inverse-volatility tests, in-sample vs out-of-sample (`excel/01–02`, `scripts/allocation_methods_oos_test.py`).
- **Risk management**: reading a professional risk report (marginal risk, tracking error, VaR, stress tests) and turning it into decisions, e.g. trimming the largest lines to lower HHI.
- **Discipline under stress**: rules written in advance and followed during the November sell-off.
- **Python & data**: pandas/NumPy analysis, formula-driven Excel built with openpyxl, a Streamlit dashboard, automated tests and CI.
- **Communication**: a weekly decision journal in English (`journal/`) and monthly reports (`reports/`).

## Repository structure
| Path | Content |
|---|---|
| `app.py` | Streamlit dashboard built from the CSV files |
| `data/portfolio/holdings.csv` | Current lines: shares, average cost, last price, sector, role |
| `data/portfolio/transactions.csv` | Every order, free share and dividend, with the reason |
| `data/portfolio/performance_log.csv` | NextWise value and CAC 40 close at each update |
| `data/portfolio/risk_aptimum.csv` | APTimum risk reports (30/11 and 14/12), one block per report date |
| `data/prices/` | Daily Euronext closes, January–September 2026 |
| `docs/methodology.md` | Objective, construction, standing rules, scenario table |
| `journal/` | Weekly reviews: market, decisions, lessons |
| `reports/` | Monthly ranking reports |
| `excel/` | Analysis workbooks `01`, `02`, `04`, `05` (fixed studies of Jan–Oct 2026 data, not updated) and the live tracker `03` (rebuilt from the CSV files) |
| `scripts/` | Rebuild the workbooks and charts; daily update script |
| `tests/` | Data-consistency checks and a dashboard smoke test |

## Run it
```bash
pip install -r requirements.txt
streamlit run app.py                 # dashboard
python scripts/make_charts.py        # README charts
python scripts/readme_snapshot.py    # numbers for the README "At a glance" table
python scripts/build_live_tracker.py # rebuild excel/03_Live_Tracker.xlsx from the CSV files
pytest                               # tests
```

### Daily update
```bash
python scripts/update_day.py --date 2026-11-23 --value 51234.56 --cac 7950.12 --prices prices_2026-11-23.csv
```
`prices_*.csv` has two columns, `ticker,price` (closing prices shown on NextWise). The script updates the holdings and the performance log, then prints the contest-rule checks.

## Status
Weeks of 30/11–04/12 and 07–11/12: two sales to lower volatility (KBC and Crédit Agricole, 03/12), a bond ETF bought with the proceeds (IEAC, filled 07/12), then no trades. Week of 14–18/12: still no trade, while the ECB raised its deposit rate to 2.75% (17/12), the Bank of England held at 4% on a 5–4 vote and the Bank of Japan went to 1.5%. Portfolio +0.35% vs CAC 40 −0.92% in the week of 14–18/12; +5.57% vs +3.90% since the start. The new APTimum report (14/12) shows lower volatility and beta than on 30/11 and a higher HHI because of a change of method. Latest weekly review: [`journal/2026-12-19.md`](journal/2026-12-19.md).

## Disclaimer
Educational project in a simulated competition — not investment advice. Prices: Euronext Live. Risk figures: APTimum report provided by NextWise.
