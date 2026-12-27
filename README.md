# Next Challenge 2026–27 — Portfolio & Risk Management

Personal project for the **NextWise Next Challenge**, a student stock-market competition on Euronext (€50,000 virtual capital, 5 October 2026 → 9 April 2027). I build and manage a low-risk, diversified portfolio, monitor it with daily data and an external risk report, and document every decision.

**Live dashboard:** [zwocbzwotqvknf8clrygvh.streamlit.app](https://zwocbzwotqvknf8clrygvh.streamlit.app/)

![Dashboard](docs/img/dashboard.png)

## At a glance (24/12/2026)

| | Portfolio | Reference |
|---|---|---|
| Value (NextWise) | **€54,769.96** | start €50,945.71 |
| Return since 05/10 | **+7.51%** | CAC 40 +6.81% |
| Week of 21–24/12 | **+1.84%** | CAC 40 +2.79% |
| Ex-ante volatility (APTimum, 24/12) | **8.2%** | benchmark 11.7% |
| Beta (APTimum, 24/12) | **0.56** | 1.00 |
| HHI (APTimum, 24/12, every fund looked through) | **2.3%** | benchmark 1.4% |
| Maximum drawdown since the start (logged closes) | **−4.3%** | CAC 40 −5.3% |
| Covid-2020 stress scenario (APTimum, 24/12) | **−19.4%** | benchmark −30.9% |
| Ranking (November, final) | Next Challenge 27th · Euronext Trading Game **5th** | |
| Lines | 24 (17 stocks, 7 ETFs) | all concentration limits met |

**About HHI.** The report gave 3.7–3.8% on 30/11 and 18/12, then 2.3% from 21/12, after 26 orders that split the largest stock lines and spread the bond part over three funds. Not all of the drop is real: since 21/12 the report also looks through bond funds (30 effective names each), which it did not do before. Measured the same way on both dates, my own calculation gives **2.9% → 2.3%** with every fund looked through, and **3.8% → 2.8%** with bond funds counted as one line. The 14/12 report (5.2%) counted each ETF as one line and is an outlier. Details: `journal/2026-12-26.md`.

![Performance vs CAC 40](docs/img/performance.png)

## Approach in one paragraph
The contest rewards risk-adjusted return and low concentration as much as raw performance, so the portfolio combines low-beta European stocks from many sectors with broad ETFs (world, Europe, emerging markets, Japan) and three euro bond ETFs (short government, inflation-linked, corporate). Every trade must pass three checks (a concrete reason, the information read, a defined destination for the money), and a five-indicator scenario table, reviewed every weekday morning, says in advance what to do when bond yields, oil, AI stocks, volatility or inflation cross a threshold. Details: [`docs/methodology.md`](docs/methodology.md).

## What this project shows
- **Portfolio construction**: four allocation methods compared in and out of sample. Maximum Sharpe went from **+25.9%** on the data it was fitted on to **−3.9%** on unseen data; minimum variance kept the lowest volatility (10.2% vs 11.7% for the CAC 40). Results in [`docs/methodology.md`](docs/methodology.md), code in `scripts/allocation_methods_oos_test.py`.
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
| `data/portfolio/risk_aptimum.csv` | APTimum risk reports (30/11, 14/12, 18/12, 21/12, 23/12 and 24/12), one block per report date |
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
python scripts/allocation_methods_oos_test.py # allocation methods, in and out of sample
python scripts/build_live_tracker.py # rebuild excel/03_Live_Tracker.xlsx from the CSV files
pytest                               # tests
```

### Daily update
```bash
python scripts/update_day.py --date 2026-11-23 --value 51234.56 --cac 7950.12 --prices prices_2026-11-23.csv
```
`prices_*.csv` has two columns, `ticker,price` (closing prices shown on NextWise). The script updates the holdings and the performance log, then prints the contest-rule checks.

## Status
After a quiet period (no trade between 08/12 and 18/12), the week of 21–24/12 was the most active so far: 30 orders in three days to lower concentration. HHI fell from 3.8% to 2.3% in the APTimum report, with volatility unchanged at 8.2% and beta up from 0.48 to 0.56. Two funds were added (euro inflation-linked government bonds and Japanese equities) and Michelin was sold. The portfolio gained 1.84% against 2.79% for the CAC 40 in a four-session rally; since the start it is at +7.51% vs +6.81%. No trade is planned before the December ranking. Latest weekly review: [`journal/2026-12-26.md`](journal/2026-12-26.md).

## Disclaimer
Educational project in a simulated competition — not investment advice. Prices: Euronext Live. Risk figures: APTimum report provided by NextWise.
