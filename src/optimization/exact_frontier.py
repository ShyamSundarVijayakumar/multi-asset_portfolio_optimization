"""Exact (non-evolutionary) solutions of the class-level problem: the check on NSGA-II in
notebook 09 and the solver for every approach in the notebook 10 backtest.

The variables are the free class weights x (RealEstate is fixed). The trading cost puts a kink into
the net return wherever a class weight equals today's; each kink is removed the standard way, with
one extra variable t >= |x - x_now| per free class, so every problem stays smooth:

    max net return                    linear program (HiGHS)
    min variance                      quadratic program (SLSQP), optionally with a net-return floor
    max net return under a risk cap   linear objective, quadratic risk constraint (SLSQP)
    at the risk target                the last one, or min variance / max net return when the
                                      target lies outside the risk range the bounds allow
"""
import warnings

import numpy as np
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, NonlinearConstraint, linprog, minimize

from src.optimization.portfolio import asset_weights, full_class_weights, portfolio_stats, project_bounded_simplex


class _Problem:
    """Variables z = [x, t]: x the free class weights, t >= |x - x_now| (only with a trading cost)."""

    def __init__(self, spec):
        self.spec, self.free = spec, spec.free_idx
        self.k = len(self.free)
        self.n_t = self.k if spec.x_now is not None else 0
        self.lo, self.hi = spec.lower[self.free], spec.upper[self.free]
        self.bounds = Bounds(np.r_[self.lo, np.zeros(self.n_t)], np.r_[self.hi, np.ones(self.n_t)])
        self.linear = [LinearConstraint(np.r_[np.ones(self.k), np.zeros(self.n_t)][None, :], spec.budget, spec.budget)]
        if self.n_t:
            eye, now = np.eye(self.k), spec.x_now[self.free]
            self.linear += [LinearConstraint(np.hstack([eye, eye]), now, np.inf),      # t + x >= x_now
                            LinearConstraint(np.hstack([-eye, eye]), -now, np.inf)]    # t - x >= -x_now
        m, self.S = spec.class_mu, spec.class_sigma
        fixed = spec.upper == spec.lower
        self.ret_grad = np.r_[m[self.free], -spec.cost_rate * np.ones(self.n_t)]      # net return is linear in z
        self.ret_fixed = float(m[fixed] @ spec.lower[fixed])
        self.var_scale = float(np.diag(self.S)[self.free].mean())                     # objectives near 1 for SLSQP
        self.ret_scale = max(float(np.abs(m[self.free]).mean()), 1e-8)

    def z(self, x):
        """z for free class weights x, with t at its smallest feasible value."""
        return np.r_[x, np.abs(x - self.spec.x_now[self.free]) if self.n_t else np.empty(0)]

    def net_return(self, x):
        return float(self.ret_grad @ self.z(x)) + self.ret_fixed

    def volatility(self, x):
        X = full_class_weights(self.spec, x)[0]
        return float(np.sqrt(X @ self.S @ X))

    def variance(self, z):
        X = full_class_weights(self.spec, z[:self.k])[0]
        g = self.S @ X
        return float(X @ g), np.r_[2 * g[self.free], np.zeros(self.n_t)]

    def feasible(self, z, constraints=(), tol=1e-8):
        ok = bool((z >= self.bounds.lb - tol).all() and (z <= self.bounds.ub + tol).all())
        for c in self.linear + list(constraints):
            v = c.A @ z if isinstance(c, LinearConstraint) else np.atleast_1d(c.fun(z))
            ok = ok and bool(((v >= c.lb - tol) & (v <= c.ub + tol)).all())
        return ok

    def solve(self, objective, x0, constraints=()):
        """Minimizes objective(z) -> (value, gradient) from free class weights x0; returns free class weights."""
        z0, cons = self.z(x0), self.linear + list(constraints)
        with warnings.catch_warnings():
            # SLSQP's line search can step a hair outside the bounds; SciPy clips the point back and
            # warns. The clipping is harmless here: the result is checked and projected below.
            warnings.filterwarnings("ignore", message="Values in x were outside bounds", category=RuntimeWarning)
            res = minimize(objective, z0, jac=True, method="SLSQP", bounds=self.bounds, constraints=cons,
                           options={"ftol": 1e-12, "maxiter": 1000})
        # Status 8 ("positive directional derivative for linesearch"): SLSQP cannot improve any further at
        # its precision. Accepted only if feasible and, when the start was feasible, no worse than the start.
        start_ok = self.feasible(z0, constraints)
        done = res.success or (res.status == 8 and (not start_ok or res.fun <= objective(z0)[0] + 1e-12))
        if not (done and self.feasible(res.x, constraints)):
            # Fallback when SLSQP does not converge: trust-constr, slower but more robust
            alt = minimize(objective, z0, jac=True, method="trust-constr", bounds=self.bounds, constraints=cons,
                           options={"gtol": 1e-10, "xtol": 1e-12, "maxiter": 5000})
            assert alt.status in (1, 2) and self.feasible(alt.x, constraints), \
                f"SLSQP failed ({res.message}) and trust-constr failed ({alt.message})"
            res = alt
        return project_bounded_simplex(res.x[:self.k], self.spec.budget, self.lo, self.hi)[0]


def _start(p):
    """A feasible start: the budget split equally, as far as the bounds allow."""
    return project_bounded_simplex(np.full(p.k, p.spec.budget / p.k), p.spec.budget, p.lo, p.hi)[0]


def _min_variance_x(p, net_return=None, x0=None):
    floor = []
    if net_return is not None:
        floor = [LinearConstraint(p.ret_grad[None, :] / p.ret_scale, (net_return - p.ret_fixed) / p.ret_scale, np.inf)]
    objective = lambda z: tuple(v / p.var_scale for v in p.variance(z))
    return p.solve(objective, _start(p) if x0 is None else x0, floor)


def _max_return_x(p):
    eye, a_ub, b_ub = np.eye(p.k), None, None
    if p.n_t:                                   # the t >= |x - x_now| rows, written as A z <= b
        now = p.spec.x_now[p.free]
        a_ub, b_ub = np.block([[-eye, -eye], [eye, -eye]]), np.r_[-now, now]
    res = linprog(-p.ret_grad, A_ub=a_ub, b_ub=b_ub, A_eq=p.linear[0].A, b_eq=[p.spec.budget],
                  bounds=np.column_stack([p.bounds.lb, p.bounds.ub]), method="highs")
    assert res.status == 0, f"max-return linear program failed: {res.message}"
    return project_bounded_simplex(res.x[:p.k], p.spec.budget, p.lo, p.hi)[0]


def _max_return_at_x(p, vol_cap, x0):
    cap2 = vol_cap ** 2
    risk = NonlinearConstraint(lambda z: (cap2 - p.variance(z)[0]) / cap2, 0.0, np.inf,
                               jac=lambda z: (-p.variance(z)[1] / cap2)[None, :])
    objective = lambda z: (-(p.ret_grad @ z) / p.ret_scale, -p.ret_grad / p.ret_scale)
    return p.solve(objective, x0, [risk])


def _assets(spec, x):
    return asset_weights(spec, full_class_weights(spec, x))[0]


def min_variance(spec, net_return=None, x0=None):
    """Lowest-risk portfolio, optionally with net return >= net_return. Asset weights."""
    return _assets(spec, _min_variance_x(_Problem(spec), net_return, x0))


def max_return(spec):
    """Highest net return the bounds allow (a linear program). Asset weights."""
    return _assets(spec, _max_return_x(_Problem(spec)))


def at_risk_target(spec, vol_target):
    """Asset weights with the highest net return whose 20-day risk is at most vol_target, and the
    rule used: "at target"; "min variance" when even the lowest-risk portfolio is above the target;
    "max return" when even the highest-return portfolio is below it."""
    p = _Problem(spec)
    x_min = _min_variance_x(p)
    if vol_target <= p.volatility(x_min):
        return _assets(spec, x_min), "min variance"
    x_max = _max_return_x(p)
    if vol_target >= p.volatility(x_max):
        return _assets(spec, x_max), "max return"
    # start inside the cap: on the segment from x_min to x_max, where its risk reaches the target
    lo, hi = 0.0, 1.0
    for _ in range(60):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if p.volatility(x_min + mid * (x_max - x_min)) <= vol_target else (lo, mid)
    return _assets(spec, _max_return_at_x(p, vol_target, x_min + lo * (x_max - x_min))), "at target"


def efficient_frontier(spec, n_points=50):
    """n_points exact frontier portfolios from min variance to max net return: class weights (one
    column per class) and portfolio_stats."""
    p = _Problem(spec)
    x_min, x_max = _min_variance_x(p), _max_return_x(p)
    rows, x = [x_min], x_min
    for target in np.linspace(p.net_return(x_min), p.net_return(x_max), n_points)[1:-1]:
        x = _min_variance_x(p, target, x0=x)
        rows.append(x)
    rows.append(x_max)
    X = full_class_weights(spec, np.vstack(rows))
    return pd.concat([pd.DataFrame(X, columns=spec.class_names), portfolio_stats(spec, asset_weights(spec, X))],
                     axis=1)


def min_volatility_at(spec, net_returns):
    """Exact lowest 20-day risk achievable at each net return in `net_returns`."""
    p = _Problem(spec)
    x_min, x_max = _min_variance_x(p), _max_return_x(p)
    r_min, r_max = p.net_return(x_min), p.net_return(x_max)
    out = []
    for r in net_returns:
        if r <= r_min:
            out.append(p.volatility(x_min))
        elif r >= r_max - 1e-12:
            out.append(p.volatility(x_max))
        else:
            out.append(p.volatility(_min_variance_x(p, r)))
    return np.array(out)
