"""Performance metrics, the winner rule and summaries (notebook 10).

All metrics are measured on the daily after-tax liquidation value ("wealth"), so they are net
of trading costs and of taxes, including taxes that holding has only deferred.

Winner rule (fixed before seeing the results it is applied to): scenario B runs every
combination of approach and rebalancing style (band, monthly) from every scheduled start date
that leaves at least a year of data. The combination with the highest MEDIAN Sharpe ratio across
those runs wins; the median is not moved by a few runs that happen to start just before an
unusual rally or crash. Two measures of confidence are reported next to it:
    Times_Best      on how many start dates each combination had the highest Sharpe
    bootstrap gap   on the longest runs (from the first start date), every combination's Sharpe
                    gap to the winner with a 95% paired block-bootstrap interval; an interval
                    that contains 0 means the backtest cannot separate the two

Comparing two combinations (e.g. the winner against your current portfolio):
    compare_runs            the longest runs: metrics and differences with bootstrap intervals
    start_date_differences  every start date: median difference and how often one was better
"""
import numpy as np
import pandas as pd

COMPARED = ["Final_Wealth_EUR", "Return_Annual", "Volatility_Annual", "Max_Drawdown", "Sharpe", "Sortino"]
LOWER_IS_BETTER = {"Volatility_Annual"}             # every other metric: higher is better
                                                    # (Max_Drawdown is negative: closer to 0 is better)


def _sharpe(r, rf_daily):
    ex = r - rf_daily
    return ex.mean() / ex.std(ddof=1) * np.sqrt(252)


def _block_samples(n, block, n_boot, seed):
    """Row indices of n_boot circular block-bootstrap samples of n days (blocks of `block` days
    with random starts, wrapping around the end)."""
    rng = np.random.default_rng(seed)
    n_blocks = int(np.ceil(n / block))
    for _ in range(n_boot):
        starts = rng.integers(0, n, size=n_blocks)
        yield ((starts[:, None] + np.arange(block)[None, :]) % n).ravel()[:n]


def _better(metric, difference):
    return difference < 0 if metric in LOWER_IS_BETTER else difference > 0


def performance(curve, log, rf_annual, start_value):
    """One row of metrics for one approach. curve: daily Value_EUR (before a final sale) and
    Wealth_EUR (after it); log: the trade log; start_value: EUR invested at the start."""
    wealth = curve["Wealth_EUR"]
    r = wealth.pct_change().dropna()
    rf_daily = rf_annual / 252
    ex = r - rf_daily
    downside = np.sqrt(np.mean(np.minimum(ex, 0.0) ** 2))
    return pd.Series({
        "Final_Wealth_EUR": wealth.iloc[-1],                 # after selling and paying the tax
        "Final_Value_EUR": curve["Value_EUR"].iloc[-1],      # before the final sale
        "Return_Annual": (wealth.iloc[-1] / start_value) ** (252 / len(r)) - 1,
        "Volatility_Annual": r.std(ddof=1) * np.sqrt(252),
        "Sharpe": _sharpe(r, rf_daily),
        "Sortino": ex.mean() / downside * np.sqrt(252),
        "Max_Drawdown": (wealth / wealth.cummax() - 1).min(),
        "Rebalances": int((log["Reason"] != "harvest").sum() - 1),   # trades after the first purchase
        "Harvests": int((log["Reason"] == "harvest").sum()),         # year-end gain harvests
        "Trades": int(log["Trades"].sum()),
        "Fees_EUR": log["Fees_EUR"].sum(),
        "Spread_EUR": log["Spread_EUR"].sum(),
        "Tax_Paid_EUR": log["Tax_EUR"].sum(),                # paid along the way (refunds netted)
    })


def sharpe_difference(r_a, r_b, rf_annual, block=20, n_boot=2000, seed=0):
    """Sharpe(a) - Sharpe(b) with a 95% circular block-bootstrap interval. Both series are
    resampled with the same blocks (paired), and blocks keep the day-to-day dependence."""
    rf_daily = rf_annual / 252
    X = pd.concat([r_a, r_b], axis=1).dropna().to_numpy()
    diffs = np.empty(n_boot)
    for b, idx in enumerate(_block_samples(len(X), block, n_boot, seed)):
        ex = X[idx] - rf_daily
        sh = ex.mean(axis=0) / ex.std(axis=0, ddof=1) * np.sqrt(252)
        diffs[b] = sh[0] - sh[1]
    point = _sharpe(pd.Series(X[:, 0]), rf_daily) - _sharpe(pd.Series(X[:, 1]), rf_daily)
    lo, hi = np.percentile(diffs, [2.5, 97.5])
    return point, lo, hi


def start_date_summary(sharpe):
    """Scenario B summary per combination. sharpe: Sharpe ratio of every run, start dates (rows)
    x combinations (columns). Times_Best counts the start dates on which a combination had the
    highest Sharpe of all. Ordered by median Sharpe, so the winner is the first row; ties keep
    the column order."""
    best = sharpe.idxmax(axis=1).value_counts()
    summary = pd.DataFrame({
        "Runs": sharpe.count(),
        "Median_Sharpe": sharpe.median(),
        "Worst_Sharpe": sharpe.min(),
        "Best_Sharpe": sharpe.max(),
        "Times_Best": [int(best.get(c, 0)) for c in sharpe.columns],
    }, index=sharpe.columns)
    return summary.sort_values("Median_Sharpe", ascending=False, kind="stable")


def gaps_to_winner(returns, winner, rf_annual, block=20, n_boot=2000, seed=0):
    """Every combination's Sharpe ratio on `returns` (daily after-tax returns of runs over the same
    days, one column per combination) and its gap to the winner with a 95% bootstrap interval.
    Separable_from_Winner is True when the whole interval is above 0. Rows keep the column order."""
    rf_daily = rf_annual / 252
    rows = []
    for name in returns.columns:
        row = {"Sharpe_Full_Run": _sharpe(returns[name].dropna(), rf_daily)}
        if name == winner:
            row.update(Gap_to_Winner=0.0, CI_Low=np.nan, CI_High=np.nan, Separable_from_Winner=np.nan)
        else:
            point, lo, hi = sharpe_difference(returns[winner], returns[name], rf_annual, block, n_boot, seed)
            row.update(Gap_to_Winner=point, CI_Low=lo, CI_High=hi, Separable_from_Winner=bool(lo > 0.0))
        rows.append(row)
    return pd.DataFrame(rows, index=returns.columns)


def window_summary(windows, approaches, benchmark="Equal weight"):
    """Scenario A summary per approach: number of windows, median / mean / worst / best after-tax
    window return, and in how many windows it ended above the benchmark started on the same day."""
    r = windows.pivot(index="Start", columns="Approach", values="Return")[list(approaches)]
    out = pd.DataFrame({"Windows": r.count(), "Median": r.median(), "Mean": r.mean(),
                        "Worst": r.min(), "Best": r.max(),
                        f"Beats_{benchmark.replace(' ', '_')}": r.gt(r[benchmark], axis=0).sum().astype(float)})
    out.loc[benchmark, f"Beats_{benchmark.replace(' ', '_')}"] = np.nan
    return out


def _return_metrics(R, rf_daily):
    """Annual compounded return, volatility, Sharpe and Sortino of every column of daily returns R."""
    ex = R - rf_daily
    downside = np.sqrt(np.mean(np.minimum(ex, 0.0) ** 2, axis=0))
    return {"Return_Annual": np.prod(1.0 + R, axis=0) ** (252 / len(R)) - 1.0,
            "Volatility_Annual": R.std(axis=0, ddof=1) * np.sqrt(252),
            "Sharpe": ex.mean(axis=0) / ex.std(axis=0, ddof=1) * np.sqrt(252),
            "Sortino": ex.mean(axis=0) / downside * np.sqrt(252)}


def compare_runs(base, alt, rf_annual, start_value, block=20, n_boot=2000, seed=0):
    """Two runs over the same days, `alt` against `base` (each a (curve, log) pair as from
    run_rule). Per metric of COMPARED: both values (as in performance), the difference
    alt - base, whether alt is better, and a 95% interval of the difference from a paired block
    bootstrap of the daily after-tax returns (both runs resampled with the same blocks). Final
    wealth and maximum drawdown get no interval: they depend on the order of the days, which
    resampling breaks up."""
    b, a = performance(*base, rf_annual, start_value), performance(*alt, rf_annual, start_value)
    returns = pd.concat([base[0]["Wealth_EUR"].pct_change(), alt[0]["Wealth_EUR"].pct_change()], axis=1).iloc[1:]
    assert len(returns) == len(base[0]) - 1 == len(alt[0]) - 1 and returns.notna().all().all(), \
        "both runs must cover the same days"
    R = returns.to_numpy()
    boot = {m: np.empty(n_boot) for m in ("Return_Annual", "Volatility_Annual", "Sharpe", "Sortino")}
    for k, idx in enumerate(_block_samples(len(R), block, n_boot, seed)):
        for m, v in _return_metrics(R[idx], rf_annual / 252).items():
            boot[m][k] = v[1] - v[0]
    rows = {}
    for m in COMPARED:
        lo, hi = np.percentile(boot[m], [2.5, 97.5]) if m in boot else (np.nan, np.nan)
        rows[m] = {"Base": b[m], "Alternative": a[m], "Difference": a[m] - b[m], "CI_Low": lo, "CI_High": hi,
                   "Alternative_Better": bool(_better(m, a[m] - b[m]))}
    return pd.DataFrame.from_dict(rows, orient="index")


def start_date_differences(base, alt, metrics=("Return_Annual", "Volatility_Annual", "Max_Drawdown", "Sharpe")):
    """Two combinations run from the same start dates (one row of metrics per start date, indexed
    by it). Per metric: the median of alt - base over the start dates and on how many of them
    alt was better (lower volatility, otherwise higher)."""
    metrics = list(metrics)
    assert base.index.sort_values().equals(alt.index.sort_values()), "both need the same start dates"
    d = alt.loc[base.index, metrics] - base[metrics]
    return pd.DataFrame({"Median_Difference": d.median(),
                         "Alternative_Better_On": [int(_better(m, d[m]).sum()) for m in metrics],
                         "Start_Dates": len(d)}, index=metrics)
