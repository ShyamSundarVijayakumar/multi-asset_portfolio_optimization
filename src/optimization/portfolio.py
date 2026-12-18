"""Class-level portfolio problem shared by the optimizers (notebook 09) and the backtest (notebook 10).

The optimizer decides one weight per asset class. Inside a class a fixed rule splits the class
weight over its assets by inverse volatility (the less volatile an asset, the larger its share).
With B the assets x classes split matrix (each column sums to 1), class weights x give the asset
weights w = B x, and every asset and every asset pair still counts:

    class expected returns   m = B' mu
    class covariance         S = B' Sigma B        (Sigma: the full asset covariance)
    expected return          x' m          = w' mu
    risk                     sqrt(x' S x)  = sqrt(w' Sigma w)

Constraints: each class between its lower and upper bound (shares of the whole portfolio), fixed
classes (RealEstate) with equal bounds, weights summing to 1. Everything is on the 20-day horizon of
optimizer_inputs.parquet.

Trading cost: moving the free classes from today's weights x_now trades sum |x - x_now| of the
portfolio and pays the spread on it; cost_rate divides that one-off cost over the holding period
(cost per 20 days), so the optimizers rank portfolios by net return = x' m - cost.
"""
from dataclasses import dataclass, replace
from functools import cached_property
from typing import Optional

import numpy as np
import pandas as pd


@dataclass(frozen=True, eq=False)
class PortfolioSpec:
    tickers: list                       # optimizer order (rows of optimizer_inputs.parquet)
    classes: pd.Series                  # Asset_Class indexed by ticker
    mu: np.ndarray                      # 20-day expected returns per asset
    sigma: np.ndarray                   # 20-day asset covariance matrix
    rf: float                           # 20-day risk-free rate
    class_names: list                   # class order of every class-weight vector
    split: np.ndarray                   # B: assets x classes, inverse-volatility shares within each class
    lower: np.ndarray                   # per class: lowest share of the whole portfolio
    upper: np.ndarray                   # per class: highest share (equal to lower for a fixed class)
    x_now: Optional[np.ndarray] = None  # today's class weights, where the trading cost starts (None: no cost)
    cost_rate: float = 0.0              # cost per unit of class turnover, per 20 days

    @cached_property
    def class_mu(self):
        return self.split.T @ self.mu

    @cached_property
    def class_sigma(self):
        return self.split.T @ self.sigma @ self.split

    @cached_property
    def members(self):
        """Assets x classes indicator: sums asset weights into class weights."""
        return (self.split > 0).astype(float)

    @property
    def free_idx(self):
        return np.flatnonzero(self.upper > self.lower)

    @property
    def budget(self):
        """Weight left for the free classes."""
        return 1.0 - float(self.lower[self.upper == self.lower].sum())


def inverse_vol_split(classes, vol, class_names):
    """B: one row per asset (order of `classes`), one column per class; column c holds the assets
    of class c weighted by 1 / volatility, summing to 1. A single-asset class gets 1."""
    vol = np.asarray(vol, dtype=float)
    assert (vol > 0).all(), "every asset needs a positive volatility"
    column = pd.Categorical(classes.to_numpy(), categories=class_names).codes
    B = np.zeros((len(vol), len(class_names)))
    B[np.arange(len(vol)), column] = 1.0 / vol
    return B / B.sum(axis=0, keepdims=True)


def build_spec(opt, sigma_df, class_bounds, fixed_class_weights):
    """PortfolioSpec from optimizer_inputs.parquet and covariance_20d.parquet.

    class_bounds: {class: (lower, upper)} for every free class, as shares of the whole portfolio;
    fixed_class_weights: {class: weight}, e.g. {"RealEstate": 0.14}. Every class needs exactly one
    of the two. The split inside each class uses the volatilities on Sigma's diagonal.
    """
    tickers = opt["Ticker"].tolist()
    assert opt["Ticker"].is_unique and opt["Date"].nunique() == 1, "one row per ticker on one date"
    assert list(sigma_df.index) == tickers and list(sigma_df.columns) == tickers, \
        "Sigma must be in the ticker order of optimizer_inputs"
    classes = opt.set_index("Ticker")["Asset_Class"]
    class_names = sorted(classes.unique())

    given = set(class_bounds) | set(fixed_class_weights)
    assert not set(class_bounds) & set(fixed_class_weights), "a class cannot have bounds and a fixed weight"
    assert given == set(class_names), \
        f"bounds or a fixed weight needed for {sorted(set(class_names) - given)}; unknown classes {sorted(given - set(class_names))}"
    bounds = {**class_bounds, **{c: (w, w) for c, w in fixed_class_weights.items()}}
    lower = np.array([bounds[c][0] for c in class_names], dtype=float)
    upper = np.array([bounds[c][1] for c in class_names], dtype=float)
    assert ((0 <= lower) & (lower <= upper) & (upper <= 1)).all(), "every class needs 0 <= lower <= upper <= 1"
    assert lower.sum() <= 1 + 1e-12 and upper.sum() >= 1 - 1e-12, \
        f"infeasible bounds: lower bounds add up to {lower.sum():.2%}, upper bounds to {upper.sum():.2%}"

    sigma = sigma_df.to_numpy(dtype=float)
    assert np.allclose(sigma, sigma.T) and np.linalg.eigvalsh(sigma).min() > 0, \
        "Sigma must be symmetric positive definite"
    spec = PortfolioSpec(tickers=tickers, classes=classes, mu=opt["Expected_Return_20D"].to_numpy(dtype=float),
                         sigma=sigma, rf=float(opt["RF_20D"].iloc[0]), class_names=class_names,
                         split=inverse_vol_split(classes, np.sqrt(np.diag(sigma)), class_names),
                         lower=lower, upper=upper)
    assert spec.budget > 0 and len(spec.free_idx), "the fixed classes must leave room for the free ones"
    return spec


def with_trading_cost(spec, x_now, cost_rate):
    """The same spec, with the trading cost of moving from today's class weights x_now (Series by
    class; classes not held count as 0). None leaves the spec without a cost, e.g. when the
    portfolio is bought from cash: then every portfolio costs the same."""
    if x_now is None:
        return spec
    unknown = set(x_now.index) - set(spec.class_names)
    assert not unknown, f"today's weights name classes the spec does not have: {sorted(unknown)}"
    now = x_now.reindex(spec.class_names, fill_value=0.0).to_numpy(dtype=float)
    return replace(spec, x_now=now, cost_rate=float(cost_rate))


def full_class_weights(spec, X):
    """Free-class weights (n x n_free) -> all class weights (n x n_classes), fixed classes inserted."""
    X = np.atleast_2d(X)
    full = np.tile(spec.lower, (X.shape[0], 1))
    full[:, spec.free_idx] = X
    return full


def asset_weights(spec, X):
    """All class weights (n x n_classes) -> asset weights (n x n_assets), w = B x."""
    return np.atleast_2d(X) @ spec.split.T


def project_bounded_simplex(V, budget, lower, upper, n_iter=100):
    """Euclidean projection of each row of V onto {lower <= x <= upper, sum(x) = budget}.

    The projection is clip(v - tau, lower, upper) for the tau that makes the row sum to budget;
    tau is found by bisection (the row sum falls as tau rises). Needs sum(lower) <= budget <= sum(upper).
    Feasible rows are returned unchanged.
    """
    V = np.atleast_2d(np.asarray(V, dtype=float))
    lo = (V - upper).min(axis=1, keepdims=True)     # every entry clips to upper: sum = sum(upper) >= budget
    hi = (V - lower).max(axis=1, keepdims=True)     # every entry clips to lower: sum = sum(lower) <= budget
    for _ in range(n_iter):
        tau = (lo + hi) / 2
        too_big = np.clip(V - tau, lower, upper).sum(axis=1, keepdims=True) > budget
        lo = np.where(too_big, tau, lo)
        hi = np.where(too_big, hi, tau)
    return np.clip(V - (lo + hi) / 2, lower, upper)


def trading_cost(spec, X):
    """20-day trading cost of each row of X (all class weights): cost_rate x the class turnover
    sum |x - x_now| over the free classes; 0 without a starting point."""
    X = np.atleast_2d(X)
    if spec.x_now is None:
        return np.zeros(len(X))
    free = spec.free_idx
    return spec.cost_rate * np.abs(X[:, free] - spec.x_now[free]).sum(axis=1)


def portfolio_stats(spec, W, horizon=20):
    """Expected return, trading cost, net return, risk and Sharpe of each row of W (asset weights,
    any within-class mix), 20-day and annualized. Sharpe uses the expected return before costs."""
    W = np.atleast_2d(W)
    ret = W @ spec.mu
    cost = trading_cost(spec, W @ spec.members)
    vol = np.sqrt(np.einsum("ij,jk,ik->i", W, spec.sigma, W))
    k = 252 / horizon                           # same convention as notebook 07 (20D x 252/20)
    return pd.DataFrame({
        "Return_20D": ret,
        "Net_Return_20D": ret - cost,
        "Volatility_20D": vol,
        "Return_Annual": ret * k,
        "Trading_Cost_Annual": cost * k,
        "Net_Return_Annual": (ret - cost) * k,
        "Volatility_Annual": vol * np.sqrt(k),
        "Sharpe_Annual": (ret - spec.rf) / vol * np.sqrt(k),
    })


def class_weights(spec, W):
    """Weights summed per asset class, one row per portfolio (rows of W: asset weights)."""
    return pd.DataFrame(np.atleast_2d(W) @ spec.members, columns=spec.class_names)


def equal_class_weight(spec):
    """Asset weights of the most equal class mix the bounds allow: the free classes share the
    budget equally, except that a class whose bound stops it sits at that bound and the others
    share the rest equally; fixed classes keep their weight, inverse volatility inside each class."""
    free = spec.free_idx
    x = project_bounded_simplex(np.full(len(free), spec.budget / len(free)), spec.budget,
                                spec.lower[free], spec.upper[free])
    return asset_weights(spec, full_class_weights(spec, x))[0]


def check_feasible(spec, W, tol=1e-8):
    """Assert that every row of W (asset weights) meets all constraints and splits each class by
    the spec's inverse-volatility shares."""
    W = np.atleast_2d(W)
    X = W @ spec.members
    assert (W >= -tol).all(), "negative weight (long-only)"
    assert np.allclose(W.sum(axis=1), 1.0, atol=tol), "weights do not sum to 1"
    assert ((X >= spec.lower - tol) & (X <= spec.upper + tol)).all(), "class weight outside its bounds"
    assert np.allclose(W, X @ spec.split.T, atol=tol), "weights inside a class differ from the inverse-volatility split"
