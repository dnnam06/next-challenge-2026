# Next Challenge 2026–27 — Portfolio & Risk Management

Personal project for the **NextWise Next Challenge**, a student stock-market competition on Euronext (€50,000 virtual capital, 5 October 2026 → 9 April 2027). I build and manage a low-risk, diversified portfolio, monitor it with daily data and an external risk report, and document every decision.

**Live dashboard:** _link to be added after deployment on Streamlit Community Cloud_

![Dashboard](docs/img/dashboard.png)

## At a glance (20/11/2026)

| | Portfolio | Reference |
|---|---|---|
| Value (NextWise) | **€51,163.58** | start €50,945.71 |
| Return since 05/10 | **+0.43%** | CAC 40 +1.02% |
| Week of 16–20/11 (AI sell-off) | **−4.3%** | CAC 40 −5.3% |
| Ex-ante volatility (APTimum) | **9.2%** | benchmark 11.9% |
| Beta (APTimum) | **0.56** | 1.00 |
| HHI, ETFs looked through | **3.8%** | down from 4.8% at the end of October |
| US tech sell-off scenario | **−3.9%** | benchmark −15.2% |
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
| `excel/` | Analysis workbooks and the live tracker |
| `scripts/` | Rebuild the workbooks and charts; daily update script |
| `tests/` | Data-consistency checks and a dashboard smoke test |

## Run it
```bash
pip install -r requirements.txt
streamlit run app.py                 # dashboard
python scripts/make_charts.py        # README charts
pytest                               # tests
```

### Daily update
```bash
python scripts/update_day.py --date 2026-11-23 --value 51234.56 --cac 7950.12 --prices prices_2026-11-23.csv
```
`prices_*.csv` has two columns, `ticker,price` (closing prices shown on NextWise). The script updates the holdings and the performance log, then prints the contest-rule checks.

## Status
Week of 16–20/11: no trades. AI-led sell-off; portfolio −4.3% vs CAC 40 −5.3%. Gap to the index narrowed from −2.3 pt (10/11) to −0.6 pt. Latest review: [`journal/2026-11-21.md`](journal/2026-11-21.md).

## Disclaimer
Educational project in a simulated competition — not investment advice. Prices: Euronext Live. Risk figures: APTimum report provided by NextWise.
