"""
Contains visualization functions for exploratory data analysis (EDA):
missing values, feature distributions, time-series samples, correlation
heatmaps and comparisons across asset classes.

Every function draws its chart in the notebook and, when `save_dir` is given,
also saves it there as a PNG (150 dpi), like the charts of notebooks 08-10.
Asset classes keep the colours they have in every notebook (class_colors).
"""

import math
import random

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from scipy.cluster.hierarchy import leaves_list, linkage
from matplotlib.ticker import FuncFormatter, LogLocator, NullFormatter
from scipy.spatial.distance import squareform

from src.optimization.optimization_plots import GRID, PALETTE, SLATE, class_colors

TEXT_MUTED = "#64748B"     # secondary text (notes, annotations)
BOX_FILL = "#D6E4F5"       # light tint of the first palette colour, for single-series boxes
LINE_STYLES = ["-", "--", ":", "-."]


def _style(ax, grid_axis="y"):
    """Light gridlines on one axis, no top or right frame (as in notebooks 08-10)."""
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(True, axis=grid_axis, color=GRID, lw=0.8)
    ax.set_axisbelow(True)


def _layout(fig, suptitle=None):
    """tight_layout, keeping a fixed band at the top for the figure title."""
    if suptitle is None:
        fig.tight_layout()
        return
    height = fig.get_figheight()
    fig.suptitle(suptitle, x=0.01, y=1 - 0.12 / height, ha="left", va="top", fontsize=13)
    fig.tight_layout(rect=(0, 0, 1, 1 - 0.55 / height))


def _number(value):
    """Short number for chart notes; float noise around zero shows as 0."""
    return "0" if abs(value) < 1e-12 else f"{value:.3g}"


def _finish(fig, save_dir, filename):
    """Saves the figure as a PNG when save_dir is given, then shows it."""
    if save_dir is not None:
        fig.savefig(save_dir / filename, dpi=150, bbox_inches="tight")
    plt.show()


def plot_missing_by_class(missing_report: pd.DataFrame, save_dir=None):
    """
    Heatmap of the % of missing rows per feature and asset class, from
    get_missing_values_by_class. Only features with missing values are shown and
    blank cells have none, so structural gaps (a class without the data, e.g. volume
    for Bond and RealEstate) read as 100% and lookback gaps (rolling windows at the
    start of each history) as a few percent in every class.
    """
    report = missing_report[missing_report["Overall (%)"] > 0]
    if report.empty:
        print("No missing values.")
        return
    classes = sorted(c for c in report.columns if c != "Overall (%)")
    table = report[classes + ["Overall (%)"]]
    values = table.to_numpy(dtype=float)

    fig, ax = plt.subplots(figsize=(1.05 * table.shape[1] + 3.5, 0.38 * len(table) + 1.4))
    im = ax.imshow(np.ma.masked_where(values == 0, values), cmap="Blues", vmin=0, vmax=100, aspect="auto")
    for i, j in zip(*np.nonzero(values)):
        v = values[i, j]
        ax.text(j, i, f"{v:.0f}" if v >= 10 else f"{v:.1f}", ha="center", va="center", fontsize=8,
                color="white" if v >= 55 else SLATE)
    ax.set_xticks(range(table.shape[1]))
    ax.set_xticklabels(classes + ["Overall"])
    ax.set_yticks(range(len(table)))
    ax.set_yticklabels(table.index)
    ax.axvline(len(classes) - 0.5, color=SLATE, lw=1)
    ax.tick_params(length=0)
    for spine in ax.spines.values():
        spine.set_visible(False)
    fig.colorbar(im, ax=ax, fraction=0.04, pad=0.02, label="% of rows missing")
    ax.set_title("Missing values by asset class (% of rows; blank = none)", loc="left", fontsize=12)
    _layout(fig)
    _finish(fig, save_dir, "missing_values_by_class.png")


def plot_feature_distributions(df: pd.DataFrame, features: list, save_dir=None, view: tuple = (0.01, 0.99)):
    """
    Two panels per feature, two features per row: a histogram of the bulk of the
    data (between the 1st and 99th percentile, so fat tails do not squash it) and a
    boxplot of the full range with every outlier, which shows the true bounds
    (RSI 0-100, volatility > 0, drawdown <= 0). The full range is also noted above
    each histogram.
    """
    valid_features = [f for f in features if f in df.columns]
    if not valid_features:
        print("No valid features provided for distribution plotting.")
        return

    nrows = math.ceil(len(valid_features) / 2)
    fig, axes = plt.subplots(nrows, 4, figsize=(16, 2.6 * nrows), squeeze=False,
                             gridspec_kw={"width_ratios": [3, 2, 3, 2]})
    for k, feature in enumerate(valid_features):
        ax_hist, ax_box = axes[k // 2][2 * (k % 2)], axes[k // 2][2 * (k % 2) + 1]
        data = df[feature].dropna()
        lo, hi = data.quantile(view[0]), data.quantile(view[1])

        ax_hist.hist(data[(data >= lo) & (data <= hi)], bins=50, color=PALETTE[0], edgecolor="white", linewidth=0.3)
        ax_hist.set_title(feature, loc="left", fontsize=11)
        ax_hist.set_title(f"{view[0] * 100:g}–{view[1] * 100:g}% view · range {_number(data.min())} to {_number(data.max())}",
                          loc="right", fontsize=8, color=TEXT_MUTED)
        ax_hist.set_ylabel("Rows")
        _style(ax_hist)

        ax_box.boxplot(data, vert=False, widths=0.5, patch_artist=True,
                       boxprops=dict(facecolor=BOX_FILL, edgecolor=SLATE, lw=0.8),
                       medianprops=dict(color=SLATE, lw=1.2), whiskerprops=dict(color=SLATE, lw=0.8),
                       capprops=dict(color=SLATE, lw=0.8),
                       flierprops=dict(marker="o", markersize=2, markerfacecolor=PALETTE[0],
                                       markeredgecolor="none", alpha=0.3))
        ax_box.set_yticks([])
        ax_box.set_title("full range with outliers", loc="left", fontsize=9, color=TEXT_MUTED)
        _style(ax_box, grid_axis="x")

    for ax in axes.flat[2 * len(valid_features):]:
        ax.axis("off")
    _layout(fig, "Feature distributions: bulk of the data (histogram) and full range with outliers (boxplot)")
    _finish(fig, save_dir, "feature_distributions.png")


def plot_time_series_sample(df: pd.DataFrame, features: list, n_assets_per_class: int = 1, seed: int = None,
                            save_dir=None):
    """
    Randomly selects assets from each class (the same ones on every run for a
    given `seed`) and plots their time series as small multiples: one row per
    feature, one column per asset class, on a shared date axis and, within a row,
    a shared value axis. Close is indexed to 100 on each asset's first date and
    drawn on a log scale, so very different price levels compare directly and
    equal percentage moves look equal.
    """
    rng = random.Random(seed)

    # Randomly select tickers per asset class
    selected_tickers = []
    for asset_class in df['Asset_Class'].unique():
        class_tickers = df[df['Asset_Class'] == asset_class]['Ticker'].unique().tolist()
        sampled = rng.sample(class_tickers, min(n_assets_per_class, len(class_tickers)))
        selected_tickers.extend(sampled)

    print(f"Selected assets for Time-Series visualization: {selected_tickers}")

    plot_df = df[df['Ticker'].isin(selected_tickers)].sort_values(["Ticker", "Date"])
    valid_features = [f for f in features if f in df.columns]
    ticker_class = plot_df.drop_duplicates("Ticker").set_index("Ticker")["Asset_Class"]
    classes = sorted(ticker_class.unique())
    colours = class_colors(df["Asset_Class"].dropna().unique())

    fig, axes = plt.subplots(len(valid_features), len(classes), sharex=True, sharey="row", squeeze=False,
                             figsize=(2.6 * len(classes) + 1.2, 2.3 * len(valid_features) + 1.0))
    for col, cls in enumerate(classes):
        tickers = [t for t in selected_tickers if ticker_class.get(t) == cls]
        axes[0, col].set_title(f"{cls}\n{', '.join(tickers)}", loc="left", fontsize=10)
        for row, feature in enumerate(valid_features):
            ax = axes[row, col]
            for k, ticker in enumerate(tickers):
                g = plot_df[plot_df["Ticker"] == ticker]
                y = g[feature]
                if feature == "Close" and y.notna().any():
                    y = 100 * y / y.dropna().iloc[0]
                ax.plot(g["Date"], y, color=colours[cls], lw=1.1, ls=LINE_STYLES[k % len(LINE_STYLES)])
            if "Drawdown" in feature:
                ax.axhline(0, color=SLATE, lw=0.8)
            _style(ax)

    for row, feature in enumerate(valid_features):
        ax = axes[row, 0]
        label = feature
        if feature == "Close":
            ax.set_yscale("log")
            ax.yaxis.set_major_locator(LogLocator(base=10, subs=(1.0, 2.0, 5.0)))
            ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:g}"))
            ax.yaxis.set_minor_formatter(NullFormatter())
            label = "Close\n(first day = 100, log)"
        elif feature.startswith("RSI"):
            ax.set_ylim(0, 100)
        elif "Volatility" in feature:
            ax.set_ylim(bottom=0)
        ax.set_ylabel(label)
    axes[-1, 0].xaxis.set_major_locator(mdates.YearLocator())
    axes[-1, 0].xaxis.set_major_formatter(mdates.DateFormatter("%Y"))

    per_class = "one asset" if n_assets_per_class == 1 else f"{n_assets_per_class} assets"
    _layout(fig, f"Time-series sample: {per_class} per asset class (rows: features, columns: classes)")
    _finish(fig, save_dir, "time_series_sample.png")


def plot_correlation_heatmap(df: pd.DataFrame, method: str = 'spearman', figsize: tuple = (14, 12), save_dir=None,
                             label_from: float = 0.8):
    """
    Lower-triangle heatmap of the correlations between all numeric columns
    (Spearman by default, to capture non-linear monotonic relationships). Columns
    are ordered by hierarchical clustering on 1 - |rho|, so features that move
    together sit next to each other, and the value is printed in every cell with
    |rho| >= label_from. Same colour scale as notebook 08: -1 blue to +1 red.
    """
    # Select only numeric columns
    numeric_df = df.select_dtypes(include=[np.number])

    # Drop zero variance columns to avoid NaNs in correlation
    variances = numeric_df.var()
    valid_numeric = numeric_df.drop(columns=variances[variances == 0].index.tolist())

    # Calculate correlation matrix
    corr = valid_numeric.corr(method=method)

    # Order: features that move together side by side (only the order changes, not the values)
    distance = (1 - corr.abs().fillna(0)).clip(lower=0).to_numpy()
    np.fill_diagonal(distance, 0)
    order = corr.columns[leaves_list(linkage(squareform(distance, checks=False), method="average"))]
    corr = corr.loc[order, order]

    # lower triangle without the diagonal; its first row and last column would be empty
    shown = corr.iloc[1:, :-1]
    values = shown.to_numpy()
    mask = np.triu(np.ones_like(values, dtype=bool), k=1)
    labels = np.where(np.abs(values) >= label_from, np.char.mod("%.2f", values), "")

    fig, ax = plt.subplots(figsize=figsize)
    sns.heatmap(shown, mask=mask, cmap="RdBu_r", vmin=-1.0, vmax=1.0, center=0, square=True,
                linewidths=0.5, linecolor="white", annot=labels, fmt="", annot_kws={"fontsize": 7},
                cbar_kws={"shrink": 0.75, "label": f"{method.capitalize()} correlation"}, ax=ax)
    ax.tick_params(length=0)
    ax.set_title(f"Feature correlation ({method.capitalize()}), related features grouped; "
                 f"values shown where |ρ| ≥ {label_from:g}", loc="left", fontsize=12)
    _layout(fig)
    _finish(fig, save_dir, f"correlation_heatmap_{method}.png")


def plot_distributions_by_class(df: pd.DataFrame, features: list, figsize_per_row: tuple = (16, 4), save_dir=None):
    """
    Plots a boxplot per feature, split by Asset Class, to compare distributions
    across the pooled universe. Outlier points are hidden (whiskers stay) since
    fat-tailed financial features otherwise compress into an unreadable sliver.
    Each class keeps its colour from the other notebooks.
    """
    n = len(features)
    ncols = 2
    nrows = math.ceil(n / ncols)
    fig, axes = plt.subplots(nrows, ncols, figsize=(figsize_per_row[0], figsize_per_row[1] * nrows), squeeze=False)
    axes = axes.flatten()
    order = sorted(df["Asset_Class"].dropna().unique())
    colours = class_colors(order)

    for ax, feature in zip(axes, features):
        data = [df.loc[df["Asset_Class"] == cls, feature].dropna().to_numpy() for cls in order]
        boxes = ax.boxplot(data, widths=0.6, patch_artist=True, showfliers=False,
                           boxprops=dict(edgecolor=SLATE, lw=0.8), medianprops=dict(color=SLATE, lw=1.2),
                           whiskerprops=dict(color=SLATE, lw=0.8), capprops=dict(color=SLATE, lw=0.8))
        for patch, cls in zip(boxes["boxes"], order):
            patch.set_facecolor(colours[cls])
        ax.set_xticks(range(1, len(order) + 1))
        ax.set_xticklabels(order, rotation=30)
        ax.set_title(feature, loc="left", fontsize=11)
        _style(ax)

    for ax in axes[len(features):]:
        ax.axis("off")

    _layout(fig, "Feature distributions by asset class (outlier points hidden)")
    _finish(fig, save_dir, "distributions_by_class.png")


def plot_class_divergence(report: pd.DataFrame, p_threshold: float = 0.05, spread_threshold: float = 1.0,
                          save_dir=None):
    """
    Dot chart of compare_feature_distributions_by_class: each feature's normalised
    median spread across asset classes (largest class median minus smallest, divided
    by the overall IQR). Filled dots have a Kruskal-Wallis p-value below p_threshold,
    hollow dots do not; the dashed line marks spread_threshold. The classes with the
    highest and lowest median are named next to each dot.
    """
    r = report.dropna(subset=["Median_Spread_Normalized"]).sort_values("Median_Spread_Normalized").reset_index(drop=True)
    significant = (r["P_Value"] < p_threshold).to_numpy()
    y = np.arange(len(r))
    x = r["Median_Spread_Normalized"].to_numpy()

    fig, ax = plt.subplots(figsize=(11, 0.4 * len(r) + 1.6))
    ax.hlines(y, 0, x, color=GRID, lw=1.5, zorder=1)
    ax.scatter(x[significant], y[significant], s=60, color=PALETTE[0], zorder=3,
               label=f"differs by class (p < {p_threshold:g})")
    ax.scatter(x[~significant], y[~significant], s=60, facecolor="white", edgecolor=PALETTE[0], linewidth=1.5,
               zorder=3, label=f"no significant difference (p ≥ {p_threshold:g})")
    ax.axvline(spread_threshold, color=SLATE, ls="--", lw=1, zorder=2)
    ax.text(spread_threshold, len(r) - 0.4, f" spread {spread_threshold:g}", color=SLATE, fontsize=8, va="bottom")
    for yi, xi, high, low in zip(y, x, r["Highest_Median_Class"], r["Lowest_Median_Class"]):
        ax.annotate(f"highest {high} · lowest {low}", (xi, yi), xytext=(9, 0), textcoords="offset points",
                    va="center", fontsize=8, color=TEXT_MUTED,
                    bbox=dict(boxstyle="square,pad=0.15", facecolor="white", edgecolor="none"))
    ax.set_yticks(y)
    ax.set_yticklabels(r["Feature"])
    ax.set_ylim(-0.7, len(r) + 0.3)
    ax.set_xlim(0, max(x.max(), spread_threshold) * 1.45)
    ax.set_xlabel("Normalised median spread across asset classes")
    _style(ax, grid_axis="x")
    ax.legend(frameon=False, loc="lower right")
    ax.set_title("Do feature distributions differ by asset class? (Kruskal-Wallis on per-ticker medians)",
                 loc="left", fontsize=12)
    _layout(fig)
    _finish(fig, save_dir, "class_divergence.png")
