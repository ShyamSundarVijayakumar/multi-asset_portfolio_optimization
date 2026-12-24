"""The saved results of notebooks 04 to 11 that the app shows: their key charts and tables with a title and one line
each, the dates they exist for, the settings of a run and the outputs of a run's executed copy.

Notebooks save their charts and tables in data/charts/<folder>/<date>/; runs from the app also keep the executed
notebook in data/notebook_runs/<date>/ (see runner.py)."""
import ast
import base64
import io
import re
import tokenize

import nbformat
import numpy as np
import pandas as pd

from src.app import runner
from src.config import DATA_DIR

CHARTS = DATA_DIR / "charts"

# Each notebook: its folder under data/charts and the files the app shows, in this order, as (file, title, one line).
# Files marked INPUT show what the run used; a file a run did not save is left out.
INPUT = "input"
RESULTS = {
    "04": (None, []),
    "05": ("eda_and_feature_qa", [
        ("missing_values_by_class.png", "Missing values by asset class",
         "Share of missing rows per feature and class: full cells are structural gaps (no volume data for Bond and "
         "RealEstate), small ones the lookback at the start of each history."),
        ("correlation_heatmap_spearman.png", "Feature correlations (Spearman)",
         "Rank correlation of every pair of features, clustered so that related features sit together; one of each "
         "pair above 0.90 is dropped."),
        ("class_divergence.png", "How much each feature differs across classes",
         "Spread of the class medians per feature: filled dots differ significantly (Kruskal-Wallis), dots right of "
         "the dashed line differ by a lot."),
        ("distributions_by_class.png", "Feature distributions by asset class",
         "Boxplots of each feature per class, to see whether a class sits in a different range than the others."),
        ("feature_distributions.png", "Feature distributions and outliers",
         "The bulk of each feature (1st to 99th percentile) and a boxplot of its full range, to check the bounds it "
         "must respect."),
        ("time_series_sample.png", "Sample assets over time",
         "One random asset per class with its price (indexed to 100, log scale) and features, a visual check of the "
         "rolling calculations."),
        ("dataset_overview.csv", "Dataset overview", "Size of the feature matrix: rows, tickers, features and dates."),
        ("asset_class_balance.csv", "Rows per asset class", "How many rows each class adds to the pooled dataset."),
        ("dropped_features.csv", "Dropped features",
         "Features removed before modelling: the raw price columns and one of each pair correlated above 0.90 in "
         "this run's data."),
        ("feature_divergence_by_class.csv", "Class differences per feature",
         "Kruskal-Wallis p-value and normalised median spread across classes: the numbers behind the divergence "
         "chart."),
        ("logical_bounds.csv", "Bound checks", "Whether each feature stays inside the bounds it must respect, such as "
         "RSI between 0 and 100."),
    ]),
    "06": (None, []),
    "07": ("walk_forward_baseline", [
        ("ic_by_fold.png", "Prediction skill per fold",
         "Information coefficient of the return and volatility models in each out-of-sample fold: a sign that flips "
         "between folds means no real signal."),
        ("synthetic_asset_volatility.csv", "Bond and RealEstate: known parameters",
         "Their return and volatility come from portfolio_platform5_input.csv, not from the models.", INPUT),
        ("walk_forward_results.csv", "Walk-forward scores", "Out-of-sample scores of the return and volatility models "
         "per fold."),
        ("return_level_mse.csv", "Return level check",
         "Out-of-sample error of the raw return forecast against flat means per day and per class: lower is better."),
        ("volatility_calibration.csv", "Volatility calibration",
         "Mean predicted against mean realized volatility per fold: a ratio near 1 means the risk level is right."),
        ("shrinkage_k_by_fold.csv", "How much of the return spread survives",
         "The weight k of the model's within-class return differences, learned out of sample; 0 means they are not "
         "used."),
        ("expected_returns.csv", "Expected returns for the optimizer",
         "Each asset's 20-day expected return: a risk-based class prior plus the model tilt that survived."),
        ("live_predictions.csv", "Live forecasts", "The final models' 20-day return and volatility forecasts for every "
         "asset on the live date."),
    ]),
    "08": ("covariance_construction", [
        ("correlation_heatmap.png", "Correlations the optimizer uses",
         "Shrunk correlations of all assets, grouped by class, with Bond and RealEstate at zero by construction; "
         "scaled by the predicted volatilities it gives the risk of any mix."),
        ("eigenvalue_spectrum.png", "Eigenvalues before and after shrinkage",
         "Sorted eigenvalues of the sample and the shrunk correlation (log scale): shrinkage lifts the smallest, "
         "where an optimizer would find falsely safe mixes."),
    ]),
    "09": ("nsga2_optimization", [
        ("input_summary.csv", "Inputs per class",
         "Per class: number of assets, bounds, today's weight and the expected return and volatility the optimizer "
         "works with.", INPUT),
        ("risk_levels.csv", "Risk levels and target", "The yearly volatility of each risk level and the target this "
         "run used.", INPUT),
        ("pareto_front.png", "Return against risk (Pareto front)",
         "NSGA-II's class mixes against the exact efficient frontier, with the risk target and the portfolios "
         "compared."),
        ("selected_class_allocation.png", "Selected class allocation",
         "Class weights of the selected mix, the exact optimum, equal class weights and your current portfolio, "
         "within each class's bounds."),
        ("class_allocation_along_front.png", "Class mix along the front",
         "How the class weights change from the lowest-risk to the highest-return end of the front."),
        ("class_allocation.csv", "Class allocation", "Class weights of the selection, the exact optimum, equal class "
         "weights and your current portfolio."),
        ("portfolio_comparison.csv", "Portfolios compared", "Expected yearly return, trading cost, net return, "
         "volatility and Sharpe of each portfolio."),
        ("holdings.csv", "Asset weights", "Each asset's weight: its class weight times its inverse-volatility share in "
         "the class."),
        ("exact_check.csv", "NSGA-II against the exact optimum",
         "Risk gap and coverage of the front: gaps well below 1% mean near-optimal."),
        ("seed_stability.csv", "Seed stability", "The selected mix with other random seeds: differences of a fraction "
         "of a point mean a reliable allocation."),
    ]),
    "10": ("walk_forward_backtest", [
        ("tax_categories.csv", "Tax categories", "The tax category of each asset that the backtest applies.", INPUT),
        ("live_class_allocation.png", "Class allocation of every approach today",
         "Class weights of the five approaches at the live date; the winner is marked in the legend."),
        ("start_date_sharpe.png", "Sharpe ratio across start dates",
         "For each approach and rebalancing style, the range of Sharpe ratios over all start dates; the marker is "
         "the median, which decides the winner."),
        ("wealth_full_period.html", "Value over the longest runs",
         "Daily value after a hypothetical sale and tax of every combination, started on the first date."),
        ("drawdowns_full_period.html", "Drawdowns over the longest runs",
         "Drop from the previous peak after tax; the legend shows each line's maximum drawdown."),
        ("current_vs_winner.png", "The winner against your current portfolio",
         "Value and drawdown of the winner and of your current portfolio traced back and held, a reference only."),
        ("window_returns.png", "One-year buy-and-hold returns",
         "After-tax return of every one-year window by its start date, one line per approach."),
        ("start_date_summary.csv", "Results across start dates",
         "Median and range of the metrics of every approach and rebalancing style; the highest median Sharpe wins."),
        ("sharpe_differences.csv", "How firm the win is", "Sharpe differences between the winner and the others, with "
         "bootstrap intervals."),
        ("live_class_allocation.csv", "Class allocation today", "Class weights of every approach and of your current "
         "portfolio at the live date."),
        ("metrics_full_period.csv", "Metrics of the longest runs",
         "Wealth, return, volatility, Sharpe, Sortino, drawdown, turnover, costs and tax of every combination."),
        ("comparison_full_period.csv", "The winner against your current portfolio",
         "Metrics of both over the same days, after costs and tax."),
    ]),
    "11": ("switching_plan", [
        ("roles.csv", "What is traded, kept or used as cash", "The role of each position in the switch.", INPUT),
        ("tax_year_so_far.csv", "Your tax year so far", "Per platform, before the switch: gains, losses, allowance "
         "used and loss pots.", INPUT),
        ("trading_costs.csv", "Trading costs", "Fee and spread per order on each platform.", INPUT),
        ("class_weights_now_after.png", "Class weights now and after the switch",
         "Your class weights today and after the orders, with each bar's value."),
        ("trades_by_class.png", "Trades per class", "Sales (red) and purchases (blue) per class in EUR, and the money "
         "kept for purchases you place yourself."),
        ("summary.csv", "Total cost of the switch", "Modelled value, orders, sales, purchases, fees, spread and the "
         "tax the switch causes."),
        ("orders.csv", "Trade list", "One order per asset and platform: what to sell where and what to buy where."),
        ("class_targets.csv", "Class targets", "Each class's value now, its target and the trades that reach it."),
        ("taxes_per_platform.csv", "Tax of the switch", "How much the switch raises your tax this year, per platform."),
        ("cash_per_platform.csv", "Cash per platform", "Cash, sales, purchases, costs and tax per platform, so every "
         "purchase can be paid where it is placed."),
        ("break_even.csv", "Break-even", "Years the winner needs to earn back the cost of the switch, for a range of "
         "yearly advantages over your current portfolio."),
    ]),
}
SHORT = {"04": "Features", "05": "EDA", "06": "Targets", "07": "Forecasts", "08": "Covariance", "09": "NSGA-II",
         "10": "Backtest", "11": "Switching plan"}
_DATE = re.compile(r"\d{4}-\d{2}-\d{2}$")
_NOISE = ("_COLS", "GROUPS")          # lists of column names rather than settings


def dates(number):
    """The dates on which the notebook saved results or ran from the app, newest first."""
    found = set()
    folder = RESULTS[number][0]
    if folder and (CHARTS / folder).is_dir():
        found |= {path.name for path in (CHARTS / folder).iterdir() if path.is_dir() and _DATE.match(path.name)}
    if runner.RUNS_DIR.is_dir():
        found |= {path.parent.name for path in runner.RUNS_DIR.glob(f"*/{number}_*.ipynb")
                  if _DATE.match(path.parent.name)}
    return sorted(found, reverse=True)


def items(number, day):
    """The key files the notebook saved on that day: (path, title, line, is_input), in the order of RESULTS."""
    folder = RESULTS[number][0]
    if not folder:
        return []
    found = []
    for entry in RESULTS[number][1]:
        path = CHARTS / folder / day / entry[0]
        if path.is_file():
            found.append((path, entry[1], entry[2], len(entry) > 3 and entry[3] == INPUT))
    return found


def other_tables(number, day):
    """The tables of that day that RESULTS does not list."""
    folder = RESULTS[number][0]
    if not folder or not (CHARTS / folder / day).is_dir():
        return []
    listed = {entry[0] for entry in RESULTS[number][1]}
    return sorted(path for path in (CHARTS / folder / day).glob("*.csv") if path.name not in listed)


def executed_copy(number, day):
    """The notebook as the app ran it on that day, with its outputs (a successful run before a failed one)."""
    copies = sorted((runner.RUNS_DIR / day).glob(f"{number}_*.ipynb"), key=lambda path: path.stem.endswith("_failed"))
    return copies[0] if copies else None


def setting_in(path, name):
    """The value a notebook or an executed copy gives a setting, e.g. 'medium' for RISK_LEVEL; None without it."""
    table = settings(path)
    values = table.loc[table["Setting"] == name, "Value"]
    return ast.literal_eval(values.iloc[0]) if len(values) else None


def risk_levels():
    """{level: its yearly volatility}, e.g. {'low': '0.5 to 5%', ...}, from src/optimization/risk_levels.py, and
    'today' (your current portfolio) as notebook 09 last found it."""
    from src.optimization.risk_levels import RISK_LEVELS
    found = {}
    for level, row in RISK_LEVELS.iterrows():
        low, high = 100 * row["From"], 100 * row["To"]
        found[level] = f"{low:.3g} to {high:.3g}%" if np.isfinite(high) else f"over {low:.3g}%"
    table = _latest_table("risk_levels.csv")
    if table is not None and "Your_Portfolio" in table and len(today := table["Your_Portfolio"].dropna()):
        found["today"] = str(today.iloc[0]).removeprefix("today ")
    return found


def class_shares():
    """{class: today's share of the portfolio in %} as notebook 09 last found it; empty before its first run."""
    table = _latest_table("input_summary.csv")
    return {} if table is None or "Today_%" not in table else table["Today_%"].to_dict()


def _latest_table(name):
    """The table of this name that notebook 09 saved last; None if there is none."""
    for day in dates("09"):
        path = CHARTS / RESULTS["09"][0] / day / name
        if path.is_file():
            return pd.read_csv(path, index_col=0)
    return None


def bounds_problem(bounds, real_estate):
    """What is wrong with class bounds {class: (lowest, highest)} in %, next to a fixed RealEstate share in %; None
    if a portfolio can meet them."""
    for name, (low, high) in bounds.items():
        if low > high:
            return f"{name}: the lowest share is above the highest."
    free = 100 - real_estate
    lowest, highest = (sum(pair[side] for pair in bounds.values()) for side in (0, 1))
    if lowest > free:
        return f"The lowest shares add up to {lowest:.4g}%, but only {free:.4g}% is free next to RealEstate."
    if highest < free:
        return f"The highest shares add up to {highest:.4g}%, but {free:.4g}% has to be placed next to RealEstate."
    return None


def read_table(path):
    """A saved table; a first column without a name (the saved row labels) becomes the index."""
    table = pd.read_csv(path)
    if len(table.columns) and str(table.columns[0]).startswith("Unnamed"):
        table = table.set_index(table.columns[0]).rename_axis(None)
    return table


def settings(path):
    """The settings of a notebook, or of a Python file such as src/config.py: its top-level NAME = value lines with
    a plain value (a number, text, list...), also several names at once (A, B = 1, 2 or A = B = 1), with their
    comment: the one on these lines and on the indented comment lines right after them, else the comment lines right
    above them. Computed values and file paths are left out."""
    if path.suffix == ".py":
        sources = [path.read_text(encoding="utf-8")]
    else:
        sources = [cell.source for cell in nbformat.read(path, as_version=4).cells if cell.cell_type == "code"]
    rows = []
    for source in sources:
        rows += _settings_in(source)
    return pd.DataFrame(rows, columns=["Setting", "Value", "Note"])


def _settings_in(source):
    """The settings in one piece of code, as {'Setting', 'Value', 'Note'} (see settings)."""
    source = "\n".join("" if line.lstrip().startswith(("%", "!")) else line for line in source.splitlines())
    try:
        tree = ast.parse(source)
        comments = {token.start[0]: token.string.lstrip("#").strip()
                    for token in tokenize.generate_tokens(io.StringIO(source).readline)
                    if token.type == tokenize.COMMENT}
    except (SyntaxError, tokenize.TokenError):
        return []
    lines = source.splitlines()
    rows = []
    for node in tree.body:
        if not isinstance(node, ast.Assign):
            continue
        pairs = []                          # (name, value) for each name the line sets
        for target in node.targets:
            if isinstance(target, ast.Name):
                pairs.append((target.id, node.value))
            elif (isinstance(target, ast.Tuple) and isinstance(node.value, ast.Tuple)
                  and len(target.elts) == len(node.value.elts)
                  and all(isinstance(name, ast.Name) for name in target.elts)):
                pairs += [(name.id, value) for name, value in zip(target.elts, node.value.elts)]
        for name, value in pairs:
            if not re.fullmatch(r"[A-Z][A-Z0-9_]+", name) or name.endswith(_NOISE):
                continue
            try:
                ast.literal_eval(value)
            except (ValueError, TypeError):
                continue
            text = ast.get_source_segment(source, value)
            rows.append({"Setting": name, "Value": text if "\n" not in text else ast.unparse(value),   # on one line
                         "Note": _note(node, comments, lines)})
    return rows


def _note(node, comments, lines):
    """The comment of an assignment (see settings), without lines that are only = or - signs."""
    parts = [comments[number] for number in range(node.lineno, node.end_lineno + 1) if number in comments]
    after = node.end_lineno + 1
    while parts and after in comments and lines[after - 1][:1].isspace() and lines[after - 1].strip().startswith("#"):
        parts.append(comments[after])
        after += 1
    if not parts:
        above = node.lineno - 1
        while above in comments and lines[above - 1].startswith("#"):
            parts.insert(0, comments[above])
            above -= 1
    return " ".join(part for part in parts if re.search(r"\w", part))


def outputs(path):
    """What a notebook shows without its code, in order: ('markdown', text), ('text', printed text),
    ('image', PNG bytes), ('html', HTML), ('plotly', figure) or ('error', (name, value, traceback))."""
    shown = []
    for cell in nbformat.read(path, as_version=4).cells:
        if cell.cell_type == "markdown":
            shown.append(("markdown", cell.source))
            continue
        for output in cell.get("outputs", []):
            kind, data = output.get("output_type"), output.get("data", {})
            if kind == "stream":
                shown.append(("text", output.get("text", "")))
            elif kind == "error":
                shown.append(("error", (output.get("ename", ""), output.get("evalue", ""),
                                        runner._COLOURS.sub("", "\n".join(output.get("traceback", []))))))
            elif "application/vnd.plotly.v1+json" in data:
                shown.append(("plotly", data["application/vnd.plotly.v1+json"]))
            elif "image/png" in data:
                shown.append(("image", base64.b64decode(data["image/png"])))
            elif "text/html" in data:
                shown.append(("html", data["text/html"]))
            elif "text/plain" in data:
                shown.append(("text", data["text/plain"]))
    return shown
