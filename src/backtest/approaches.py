"""The approaches' inputs and target weights at one rebalance date (notebook 10).

Every approach sets one weight per asset class within the same class bounds, splits each class over
its assets by inverse volatility (from its own volatilities) and uses the same shrunk correlation R
and the same exact solver; only the expected returns, the volatilities and the rule for choosing
the class weights differ. Your current portfolio runs alongside them as a reference:

    approach                        expected returns      volatilities   class weights
    Pipeline                        notebook 07 prior     predicted      highest net return at the
    Prior + historical covariance   notebook 07 prior     historical     risk target (TARGETED)
    Historical mean-variance        historical mean       historical
    Historical min-variance         -                     historical     min variance
    Equal weight                    -                     historical     as equal as the bounds allow
                                                          (split only)
    Current portfolio (reference)   -                     -              the mix that grows into
                                                                         today's weights if held
                                                                         (drift_adjusted)

Net return = expected return minus the trading cost of moving the class weights from where the
portfolio stands (with_trading_cost); min variance and equal weight ignore returns and costs.
The model approaches use only data up to the rebalance date. The current portfolio is a reference
and never a candidate: today's weights are known only at the end of the test period, so placing
them on a past date would use information from after that date (look-ahead). drift_adjusted traces
them back by the price moves in between; the assets held today still come from the end of the
period, so the reference keeps some look-ahead and is read as orientation, not as evidence.
"""
import numpy as np
import pandas as pd

from src.calibration.shrinkage import build_expected_returns, class_betas, class_portfolio_vol
from src.optimization.exact_frontier import at_risk_target, min_variance
from src.optimization.portfolio import build_spec, equal_class_weight, with_trading_cost
from src.risk.covariance import align_returns, build_covariance, embed_synthetic, shrunk_correlation

MODEL_APPROACHES = ["Pipeline", "Prior + historical covariance", "Historical mean-variance",
                    "Historical min-variance", "Equal weight"]
TARGETED = MODEL_APPROACHES[:3]                      # highest net return at the risk target
CURRENT = "Current portfolio"                         # the reference: shown everywhere, never a candidate
APPROACHES = MODEL_APPROACHES + [CURRENT]


def drift_adjusted(weights, prices, date, fixed):
    """The weights on `date` that grow into `weights` by the last date of `prices` if held
    untouched: each traded asset's weight divided by its growth from `date` to that last date,
    rescaled to the share the fixed assets leave. Fixed assets (RealEstate) keep their weight,
    as in every approach. This traces today's weights back without the look-ahead that price
    moves would otherwise carry into the past."""
    traded = ~weights.index.isin(list(fixed))
    held = weights[traded] / (prices.iloc[-1] / prices.loc[date])[weights.index[traded]]
    out = weights.copy()
    out[traded] = held / held.sum() * weights[traded].sum()
    return out


def predictions_asof(oos_preds, target, date, tickers, max_age_days=7):
    """Each ticker's latest out-of-sample prediction on or before `date` (no look-ahead),
    with its fold. oos_preds needs a Ticker column. Stops if a ticker has none or only an old one."""
    p = oos_preds[(oos_preds["Target"] == target) & (oos_preds["Date"] <= date)]
    last = p.sort_values("Date").drop_duplicates("Ticker", keep="last").set_index("Ticker")
    missing = sorted(set(tickers) - set(last.index))
    assert not missing, f"no {target} prediction on or before {date:%Y-%m-%d} for: {missing}"
    age = (pd.Timestamp(date) - last.loc[tickers, "Date"]).dt.days
    assert age.max() <= max_age_days, f"prediction older than {max_age_days} days at {date:%Y-%m-%d}: {age.idxmax()}"
    return last.loc[tickers, "Raw_Prediction"], last.loc[tickers, "Fold"]


def synthetic_vol(history, tickers, floor=1e-4):
    """Annualized realized volatility of the synthetic assets from all history up to the date
    (notebook 07, Step 06 uses the same estimate on the full history)."""
    r = history[history["Ticker"].isin(tickers)].groupby("Ticker")["Log_Return_1D"].std()
    return (r * np.sqrt(252)).clip(lower=floor).loc[tickers]


def historical_inputs(history, window_returns, tickers, horizon=20, floor=1e-4):
    """Historical 20-day expected returns (mean daily simple return x horizon, all history
    up to the date) and annualized volatilities (same window as the correlation)."""
    simple = np.expm1(history[history["Ticker"].isin(tickers)].set_index("Ticker")["Log_Return_1D"])
    mu = simple.groupby(level=0).mean().loc[tickers] * horizon
    vol = (window_returns[tickers].std() * np.sqrt(252)).clip(lower=floor)
    return mu, vol


def prior_returns(history, classes, ret_pred, vol_pred, k, rf_annual, sr0, overrides, horizon=20):
    """Notebook 07's expected returns at the date: risk-based prior (equal class Sharpe sr0,
    beta within the class from predicted volatilities) plus the gated tilt k."""
    latest = pd.DataFrame({"Ticker": classes.index, "Asset_Class": classes.to_numpy(),
                           "Pred_Return": ret_pred.loc[classes.index].to_numpy(),
                           "Pred_Vol": vol_pred.loc[classes.index].to_numpy()})
    betas = class_betas(history, classes, vol=vol_pred)
    class_vol = class_portfolio_vol(history, classes, vol=vol_pred)
    mu = build_expected_returns(latest, pred_col="Pred_Return", vol_col="Pred_Vol", k_tilt=k,
                                rf_annual=rf_annual, sr0=sr0, horizon=horizon, overrides=overrides,
                                beta=betas, class_vol=class_vol)
    return mu.set_index("Ticker")["Expected_Return_20D"]


def _spec(tickers, classes, mu, vol_annual, R, rf20, class_bounds, fixed_class_weights, date, horizon=20):
    sigma = build_covariance(R, vol_annual.loc[tickers] * np.sqrt(horizon / 252))
    opt = pd.DataFrame({"Date": date, "Ticker": tickers, "Asset_Class": classes.loc[tickers].to_numpy(),
                        "Expected_Return_20D": mu.loc[tickers].to_numpy(), "RF_20D": rf20})
    return build_spec(opt, sigma, class_bounds, fixed_class_weights)


def target_weights(spec_by_name, vol_target, x_now=None, cost_rate=0.0):
    """Asset weights per approach from their specs, and the rule each one used. The TARGETED
    approaches take the highest net return whose 20-day risk is at most vol_target, net of the
    cost of moving from x_now[name] (class weights; x_now None: bought from cash, so no cost);
    min variance and equal weight need neither."""
    W, rule = {}, {}
    for name, spec in spec_by_name.items():
        if name == "Equal weight":
            W[name], rule[name] = equal_class_weight(spec), "equal within bounds"
        elif name == "Historical min-variance":
            W[name], rule[name] = min_variance(spec), "min variance"
        else:
            start = None if x_now is None else x_now[name]
            W[name], rule[name] = at_risk_target(with_trading_cost(spec, start, cost_rate), vol_target)
    return W, rule


def grown_classes(weights, prices, start, end, classes):
    """Class weights on `end` of a portfolio bought with `weights` (Series by ticker) on `start` and
    left untouched: where it stands when the next target is chosen."""
    held = weights * (prices.loc[end] / prices.loc[start])[weights.index]
    return (held / held.sum()).groupby(classes.loc[weights.index]).sum()


def specs_at_date(date, features, oos_preds, k_by_fold, classes, synthetic_classes, window,
                  rf_annual, re_return, sr0, class_bounds, fixed_class_weights, horizon=20):
    """All five approaches' PortfolioSpecs at one rebalance date, from data up to that date."""
    tickers = classes.index.tolist()
    synthetic = classes.index[classes.isin(synthetic_classes)].tolist()
    market = [t for t in tickers if t not in synthetic]
    history = features[features["Date"] <= date]

    aligned, _ = align_returns(history, tickers)
    win = aligned.iloc[-window:]
    assert len(win) == window, f"only {len(win)} common dates before {date:%Y-%m-%d}, need {window}"
    _, R_market, _ = shrunk_correlation(win[market])
    R = embed_synthetic(R_market, tickers)

    ret_pred, folds = predictions_asof(oos_preds, "Forward_Return_20D", date, tickers)
    vol_pred, _ = predictions_asof(oos_preds, "Forward_Volatility_20D", date, tickers)
    vol_pred = vol_pred.copy()
    vol_pred.loc[synthetic] = synthetic_vol(history, synthetic)
    k = float(k_by_fold[int(folds.loc[market].mode().iloc[0])])

    mu_prior = prior_returns(history, classes, ret_pred, vol_pred, k, rf_annual, sr0,
                             overrides={"Bond": rf_annual, "RealEstate": re_return}, horizon=horizon)
    mu_hist, vol_hist = historical_inputs(history, win, tickers, horizon=horizon)
    rf20 = rf_annual * horizon / 252
    args = (R, rf20, class_bounds, fixed_class_weights, date, horizon)
    return {
        "Pipeline": _spec(tickers, classes, mu_prior, vol_pred, *args),
        "Prior + historical covariance": _spec(tickers, classes, mu_prior, vol_hist, *args),
        "Historical mean-variance": _spec(tickers, classes, mu_hist, vol_hist, *args),
        "Historical min-variance": _spec(tickers, classes, mu_hist, vol_hist, *args),
        "Equal weight": _spec(tickers, classes, mu_hist, vol_hist, *args),
    }, k


def prediction_matrix(oos_preds, target, calendar):
    """Date x Ticker table of each ticker's latest out-of-sample prediction on or before every
    calendar date (no look-ahead); NaN before a ticker's first prediction."""
    p = oos_preds[oos_preds["Target"] == target].pivot_table(
        index="Date", columns="Ticker", values="Raw_Prediction", aggfunc="last")
    return p.reindex(p.index.union(calendar)).sort_index().ffill().reindex(calendar)
