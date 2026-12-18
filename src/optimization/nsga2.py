"""NSGA-II for the pipeline's class allocation (notebook 09).

Genetic-algorithm view:
    individual   the weights of the free asset classes (the fixed RealEstate weight is not a gene);
                 inside each class the assets follow the inverse-volatility split
    feasibility  every individual is projected onto {lower <= x <= upper, sum = budget}
                 (repair), so no penalties are needed
    objectives   minimize -(x'm - trading cost)   (maximize the expected 20-day net return)
                 minimize sqrt(x' S x)             (20-day risk, from every asset pair)
    selection    the highest net return at the risk target (select_at_target)
"""
import numpy as np
import pandas as pd
from pymoo.algorithms.moo.nsga2 import NSGA2
from pymoo.core.problem import Problem
from pymoo.core.repair import Repair
from pymoo.core.sampling import Sampling
from pymoo.operators.crossover.sbx import SBX
from pymoo.operators.mutation.pm import PM
from pymoo.optimize import minimize

from src.optimization.portfolio import asset_weights, full_class_weights, portfolio_stats, project_bounded_simplex


def _repair(spec, X):
    free = spec.free_idx
    return project_bounded_simplex(X, spec.budget, spec.lower[free], spec.upper[free])


class ClassAllocationProblem(Problem):
    def __init__(self, spec):
        free = spec.free_idx
        super().__init__(n_var=len(free), n_obj=2, xl=spec.lower[free], xu=spec.upper[free])
        self.spec = spec

    def _evaluate(self, X, out, *args, **kwargs):
        stats = portfolio_stats(self.spec, asset_weights(self.spec, full_class_weights(self.spec, X)))
        out["F"] = np.column_stack([-stats["Net_Return_20D"], stats["Volatility_20D"]])


class BoundedSimplexRepair(Repair):
    def _do(self, problem, X, **kwargs):
        return _repair(problem.spec, X)


class DirichletSampling(Sampling):
    """Random class mixes from Dirichlet draws whose concentration varies per individual, so the
    first generation holds both even and concentrated mixes; repaired onto the bounds."""

    def _do(self, problem, n_samples, *args, random_state=None, **kwargs):
        rng = random_state if random_state is not None else np.random.default_rng()
        alpha = 10 ** rng.uniform(-1.0, 1.0, size=(n_samples, 1))
        G = rng.gamma(np.broadcast_to(alpha, (n_samples, problem.n_var)))
        return _repair(problem.spec, G / G.sum(axis=1, keepdims=True) * problem.spec.budget)


def run_nsga2(spec, pop_size=200, n_gen=500, seed=42):
    """Runs NSGA-II and returns its Pareto front: one row per portfolio with the class weights (one
    column per class) and portfolio_stats, sorted by risk."""
    algorithm = NSGA2(pop_size=pop_size, sampling=DirichletSampling(),
                      crossover=SBX(prob=0.9, eta=15), mutation=PM(eta=20),
                      repair=BoundedSimplexRepair(), eliminate_duplicates=True)
    res = minimize(ClassAllocationProblem(spec), algorithm, ("n_gen", n_gen), seed=seed, verbose=False)
    X = full_class_weights(spec, res.X)
    front = pd.concat([pd.DataFrame(X, columns=spec.class_names), portfolio_stats(spec, asset_weights(spec, X))],
                      axis=1)
    return front.sort_values("Volatility_20D").reset_index(drop=True)


def select_at_target(front, vol_target):
    """Index of the front portfolio with the highest net return whose 20-day risk is at most
    vol_target, and the rule used: "at target"; "max return" when the whole front is below the
    target; "min variance" (the lowest-risk portfolio) when the whole front is above it."""
    vol = front["Volatility_20D"]
    if vol_target < vol.min():
        return int(vol.idxmin()), "min variance"
    within = front.loc[vol <= vol_target, "Net_Return_20D"]
    return int(within.idxmax()), ("max return" if vol_target >= vol.max() else "at target")
