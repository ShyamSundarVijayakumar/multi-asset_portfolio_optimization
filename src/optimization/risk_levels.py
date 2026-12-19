"""Risk levels and the risk target of notebooks 09 and 10.

The ranges follow the EU's market-risk classes for retail investment products (PRIIPs key
information document, Commission Delegated Regulation (EU) 2017/653, Annex II, point 2), which rank
a product by its yearly VaR-equivalent volatility; for normally distributed returns that is the
ordinary yearly volatility. Four levels group the seven classes; a level's target is the middle of
its range, so a portfolio built for it sits inside the range rather than on its edge:

    level       yearly volatility   PRIIPs classes   target
    low         below 5%            1-2              2.5%
    medium      5% to 12%           3                8.5%
    high        12% to 20%          4                16%
    very high   20% and above       5-7              25% (the middle of class 5, 20-30%)
"""
import numpy as np
import pandas as pd

RISK_LEVELS = pd.DataFrame({"From": [0.0, 0.05, 0.12, 0.20],
                            "To": [0.05, 0.12, 0.20, np.inf],
                            "PRIIPs_Classes": ["1-2", "3", "4", "5-7"],
                            "Target": [0.025, 0.085, 0.16, 0.25]},
                           index=pd.Index(["low", "medium", "high", "very high"], name="Level"))


def risk_level(vol_annual):
    """Name of the level whose range holds a yearly volatility."""
    inside = (RISK_LEVELS["From"] <= vol_annual) & (vol_annual < RISK_LEVELS["To"])
    return str(RISK_LEVELS.index[inside][0])


def risk_target(choice, today_vol_annual):
    """Yearly volatility target: "today" keeps today's portfolio volatility, a level name takes the
    middle of that level's range, a number is used as it is (0.10 = 10% a year)."""
    if isinstance(choice, str):
        if choice == "today":
            return float(today_vol_annual)
        assert choice in RISK_LEVELS.index, \
            f"RISK_LEVEL must be 'today', one of {list(RISK_LEVELS.index)} or a yearly volatility such as 0.10"
        return float(RISK_LEVELS.loc[choice, "Target"])
    assert 0 < choice < 1, "a numeric risk target is a yearly volatility between 0 and 1, e.g. 0.10 for 10%"
    return float(choice)


def annual_volatility(weights, sigma_df, horizon=20):
    """Yearly volatility of a portfolio (weights: Series by ticker) under a 20-day covariance."""
    unknown = set(weights.index) - set(sigma_df.index)
    assert not unknown, f"weights for tickers the covariance does not have: {sorted(unknown)}"
    w = weights.reindex(sigma_df.index, fill_value=0.0).to_numpy(dtype=float)
    return float(np.sqrt(w @ sigma_df.to_numpy(dtype=float) @ w * 252 / horizon))
