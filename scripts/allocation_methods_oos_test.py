"""
Compare four ways of weighting the 40 CAC 40 stocks, in sample and out of sample.

Run from the repository root:
    python scripts/allocation_methods_oos_test.py

Method: weights are fitted on January-June 2026 and then held on July-September 2026,
a period the optimiser has not seen. The in-sample table (fit and test on the whole
January-September period) shows how flattering a back-test becomes when this is not done.
Prices only (no dividends), daily rebalancing to the fitted weights, no transaction costs.
"""
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.optimize import minimize

PRICES = Path(__file__).resolve().parents[1] / "data" / "prices"
CAP = 0.08                 # maximum weight per stock in the optimised portfolios
SPLIT = "2026-07-01"       # fit before this date, test from this date
CAC40_STOCKS = (
    "AC AI AIR MT CS BNP EN BVI CAP CA ACA BN DSY FGR ENGI EL ERF ENX RMS KER "
    "OR LR MC ML ORA RI PUB RNO SAF SGO SAN SU GLE STLAP STMPA HO TTE URW VIE DG"
).split()


def load_returns() -> tuple[pd.DataFrame, pd.Series]:
    """Daily returns of the 40 stocks and of the index."""
    prices = pd.DataFrame({
        t: pd.read_csv(PRICES / f"{t}.csv", parse_dates=["date"]).set_index("date")["close"]
        for t in CAC40_STOCKS + ["CAC40"]
    }).sort_index()
    returns = prices.pct_change().dropna()
    return returns[CAC40_STOCKS], returns["CAC40"]


def optimise(objective, n: int) -> np.ndarray:
    """Long-only weights that sum to 1, each at most CAP."""
    result = minimize(objective, np.ones(n) / n, method="SLSQP", bounds=[(0, CAP)] * n,
                      constraints={"type": "eq", "fun": lambda w: w.sum() - 1})
    if not result.success:
        raise RuntimeError(result.message)
    return result.x


def fit_weights(returns: pd.DataFrame) -> dict[str, np.ndarray]:
    n = returns.shape[1]
    mean = returns.mean().values * 1e2          # scaled so that the solver converges well
    cov = returns.cov().values * 1e4
    inverse_vol = 1 / returns.std().values
    return {
        "Equal weight": np.ones(n) / n,
        "Inverse volatility": inverse_vol / inverse_vol.sum(),
        "Minimum variance": optimise(lambda w: w @ cov @ w, n),
        "Maximum Sharpe": optimise(lambda w: -(w @ mean) / np.sqrt(w @ cov @ w), n),
    }


def statistics(daily: pd.Series, market: pd.Series) -> dict[str, str]:
    value = (1 + daily).cumprod()
    return {
        "Return": f"{value.iloc[-1] - 1:+.1%}",
        "Volatility": f"{daily.std() * np.sqrt(252):.1%}",
        "Max drawdown": f"{(value / value.cummax() - 1).min():.1%}",
        "Beta": f"{daily.cov(market) / market.var():.2f}",
    }


def compare(weights: dict, returns: pd.DataFrame, market: pd.Series) -> pd.DataFrame:
    rows = {name: statistics(returns @ w, market) for name, w in weights.items()}
    rows["CAC 40"] = statistics(market, market)
    return pd.DataFrame(rows).T


def main():
    returns, market = load_returns()
    train, test = returns[returns.index < SPLIT], returns[returns.index >= SPLIT]

    print("In sample: fitted and tested on January-September 2026")
    print(compare(fit_weights(returns), returns, market).to_string())
    print("\nOut of sample: fitted on January-June, tested on July-September 2026")
    print(compare(fit_weights(train), test, market[test.index]).to_string())


if __name__ == "__main__":
    main()
