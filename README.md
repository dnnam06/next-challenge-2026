# Next Challenge 2026–27 — Portfolio & Risk Management

Personal project for the **NextWise Next Challenge**, a student stock-market competition on Euronext (€50,000 virtual capital, 5 October 2026 → 9 April 2027). I build and manage a low-risk, diversified portfolio, monitor it with daily data and an external risk report, and document every decision.

**Live dashboard:** _link to be added after deployment on Streamlit Community Cloud_

![Dashboard](docs/img/dashboard.png)

## At a glance (11/12/2026)

| | Portfolio | Reference |
|---|---|---|
| Value (NextWise) | **€53,594.67** | start €50,945.71 |
| Return since 05/10 | **+5.20%** | CAC 40 +4.87% |
| Week of 07–11/12 | **−0.79%** | CAC 40 −1.40% |
| Ex-ante volatility (APTimum, 30/11) | **8.6%** | benchmark 11.5% |
| Beta (APTimum, 30/11) | **0.57** | 1.00 |
| HHI, ETFs looked through | **3.7%** | down from 4.8% at the end of October |
| US tech sell-off scenario | **−3.6%** | benchmark −14.4% |
| Ranking (November, final) | Next Challenge 27th · Euronext Trading Game **5th** | |
| Lines | 23 (18 stocks, 5 ETFs) | all contest rules met |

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
| `data/portfolio/risk_aptimum.csv` | Latest APTimum risk report (official risk figures) |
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
Weeks of 30/11–04/12 and 07–11/12: two sales to lower volatility (KBC and Crédit Agricole, 03/12), a bond ETF bought with the proceeds (IEAC, filled 07/12), then no trades while the Fed raised rates by 25 bp (09/12) and AI-financing worries hit markets (10–11/12). Portfolio −0.79% vs CAC 40 −1.40% in the week of 07–11/12; +5.20% vs +4.87% since the start. Latest weekly review: [`journal/2026-11-28.md`](journal/2026-11-28.md) (reviews for December still to be written).

## Disclaimer
Educational project in a simulated competition — not investment advice. Prices: Euronext Live. Risk figures: APTimum report provided by NextWise.
