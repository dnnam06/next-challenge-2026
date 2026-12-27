# Methodology

How the portfolio is built, monitored and changed. Rules are written before they are needed, so that decisions in a falling or euphoric market follow a plan instead of a mood.

## 1. Objective and scoring

The NextWise Next Challenge ranks portfolios on more than raw return. The October ranking showed the weights in practice:

| Criterion | What it rewards | Lesson |
|---|---|---|
| Gross performance | Return since the start | About +1.4% of extra return was worth only ~0.5 point |
| Risk-adjusted performance | Return per unit of volatility | The largest gap to the leader in October |
| HHI (concentration; how funds are counted is not published) | Many small, unrelated exposures | Worth a full point on its own |
| Sectors, diversification ratio, UCITS 5/10/40 | Breadth and contest compliance | Must stay "OK" at all times |

The strategy therefore targets **low volatility, low concentration and steady return**, accepting that the portfolio will lag the CAC 40 in strong rallies.

## 2. Construction

1. **Universe analysis** (`excel/01_…`): return, volatility, beta, drawdown and correlation for the 40 CAC 40 stocks, January–September 2026.
2. **Allocation tests** (`excel/02_…`, `scripts/allocation_methods_oos_test.py`): equal weight, inverse volatility, minimum variance and maximum Sharpe, fitted on January–June and tested on July–September. Results (prices only, no costs):

   | Method | In sample, Jan–Sep: return / volatility | Out of sample, Jul–Sep: return / volatility / max drawdown |
   |---|---|---|
   | Equal weight | −2.1% / 14.9% | −5.0% / 11.7% / −9.3% |
   | Inverse volatility | −1.4% / 14.0% | −5.3% / 11.0% / −9.1% |
   | Minimum variance | +5.0% / 10.0% | **−2.8%** / **10.2%** / −7.4% |
   | Maximum Sharpe | **+25.9%** / 12.9% | −3.9% / 10.6% / **−5.6%** |
   | CAC 40 | −2.8% / 14.8% | −5.2% / 11.7% / −8.7% |

   The maximum-Sharpe portfolio looks excellent on the data it was fitted on and loses money on the data it was not: past returns are a poor estimate of future ones. Minimum variance relies on the covariance matrix only, and its low volatility carried over better, which is why I used it to screen the stocks. One test period of three months is an indication, not a proof.
3. **Selection**: low-beta, low-correlation stocks across sectors, plus broad equity ETFs (world, Europe, emerging markets, Japan) and three euro bond ETFs (short government, inflation-linked, corporate).
4. **Look-through effect**: NextWise's scoring FAQ says that securities inside ETFs count for HHI, so a broad ETF adds weight without adding much concentration; this is why the largest line is a world ETF. APTimum has used three counting methods so far: equity funds looked through and bond funds as one line (30/11 and 18/12), each ETF as one line (14/12 only), and every fund looked through (since 21/12). I therefore compute HHI all three ways and look for changes that lower it under all of them (see `journal/2026-12-19.md` and `journal/2026-12-26.md`).

## 3. Standing rules

| Rule | Threshold | Action |
|---|---|---|
| Maximum line | 15% for individual players in the contest FAQ; I apply 10% (UCITS 5/10/40) · review at **9.8%** | Trim back to ~7–8% |
| Lines above 5% | Sum ≤ 40% (UCITS 5/10/40) | Trim the largest single stocks |
| Number of lines | ≥ 20 | Replace, never just sell |
| Profit-taking | Gain > 15% **and** weight > 6%, or price above the analyst consensus target | Sell about one third |
| Guidance cut | Structural (demand, margins) vs one-off (incident, accounting) | Act on structural cuts only |
| Line-specific review levels | e.g. a price floor set after a weak quarter | Re-examine the thesis, not automatic selling |
| Switching | Prefer **half switches** | Limits the cost of being wrong on timing |

**Three checks before every trade** (replaced a "maximum two changes per week" limit, since the contest has no trading fees):
1. A concrete reason (a rule, a result, a risk figure), not a feeling.
2. The relevant information has been read (results, guidance, risk report).
3. The destination of the money is decided before selling.

The contest FAQ refers to 5/10/40 for clubs and to ≥ 10 securities, ≥ 4 sectors and ≤ 15% per line for individual players. The October score sheet still gave a point for "UCITS 5/10/40", so I follow the stricter rule.

## 4. Scenario table (checked every weekday morning)

| Indicator | Trigger | Pre-agreed action |
|---|---|---|
| French 10-year yield (OAT) | > 5.2% | Reduce French bank exposure, review insurers |
| Brent crude | Close < $90 or > $115 | Trim the oil major below $90; check the 9.8% limit above $115 |
| Nasdaq / AI news | > 10% below its peak | No new purchases of AI-exposed ETFs or stocks |
| VIX | > 25 | **No panic selling**; let the defensive lines work |
| Euro inflation / ECB | > 4% or a hike signal | Watch utilities and infrastructure; the short bond ETF is the buffer |

Indicators are colour-coded green / amber / red in a short daily brief. A trigger must be met on a **closing** basis; intraday touches do not count.

## 5. Risk monitoring

- **Official source**: the APTimum market risk report provided by NextWise (ex-ante volatility, beta, VaR, tracking error, HHI, effective number of securities, marginal contribution to risk, historical stress scenarios). Its figures are stored in `data/portfolio/risk_aptimum.csv` and shown first in the dashboard.
- **Own calculations**: realised volatility, beta and drawdown from the daily NextWise values, shown in the dashboard. They are cross-checks, not the reference.
- **Marginal risk**: lines whose share of portfolio risk exceeds their weight (so far, financials) are the first candidates when risk must be reduced.

## 6. Records

- `data/portfolio/` — holdings, transactions (with the reason for each order) and the daily NextWise value against the CAC 40.
- `journal/` — one review per week: market events, decisions and what was learned.
- `reports/` — one summary per monthly ranking.
- `excel/03_Live_Tracker.xlsx` — formula-driven tracker rebuilt by `scripts/build_live_tracker.py`.
