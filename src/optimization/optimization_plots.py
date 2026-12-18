"""Plots for the NSGA-II class allocation (notebook 09)."""
import matplotlib.pyplot as plt
import numpy as np

# categorical palette in fixed order; classes get slots alphabetically so a class keeps its colour
PALETTE = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300", "#6250d6", "#e34948"]
SLATE, SLATE_LIGHT, GRID = "#334155", "#94A3B8", "#E2E8F0"
BAND = "#F1F5F9"                                    # light fill behind bars: the allowed range of a class
REFERENCE = "Current portfolio"                      # the reference, drawn in dark slate in every chart
PORTFOLIO_COLOURS = {"NSGA-II at risk target": PALETTE[1], "Exact at risk target": PALETTE[2],
                     "Equal weight": PALETTE[6], REFERENCE: SLATE}   # the same colour in every chart


def class_colors(classes):
    return {c: PALETTE[i % len(PALETTE)] for i, c in enumerate(sorted(set(classes)))}


def _style(ax):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(True, axis="y", color=GRID, lw=0.8)
    ax.set_axisbelow(True)


def _save(fig, save_dir, filename):
    fig.tight_layout()
    if save_dir is not None:
        fig.savefig(save_dir / filename, dpi=150, bbox_inches="tight")
    plt.show()


def plot_pareto_front(front, exact, compare, target_annual, save_dir=None):
    """NSGA-II front against the exact efficient frontier, annualized, with the risk target and the
    compared portfolios (rows of `compare`: NSGA-II and exact at the target, equal weight, today's)."""
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.plot(exact["Volatility_Annual"] * 100, exact["Net_Return_Annual"] * 100, color=SLATE, lw=2,
            label="Exact efficient frontier", zorder=2)
    ax.scatter(front["Volatility_Annual"] * 100, front["Net_Return_Annual"] * 100, s=14, color=PALETTE[0],
               alpha=0.8, label="NSGA-II front", zorder=3)
    ax.axvline(target_annual * 100, color=SLATE_LIGHT, lw=1.2, ls="--", zorder=1)
    ax.annotate("risk target", (target_annual * 100, 0.02), xycoords=("data", "axes fraction"), xytext=(-4, 0),
                textcoords="offset points", ha="right", fontsize=9, color=SLATE)
    # marker, size, filled; the exact optimum is hollow and drawn on top, so the NSGA-II star under it stays visible
    markers = {"NSGA-II at risk target": ("*", 300, True), "Exact at risk target": ("D", 110, False),
               "Equal weight": ("s", 70, True), REFERENCE: ("o", 70, True)}
    for z, (name, (m, s, filled)) in enumerate(markers.items()):
        if name not in compare.index:
            continue
        c = PORTFOLIO_COLOURS[name]
        x, y = compare.loc[name, "Volatility_Annual"] * 100, compare.loc[name, "Net_Return_Annual"] * 100
        ax.scatter(x, y, marker=m, s=s, label=name, zorder=4 + z,
                   **({"color": c, "edgecolor": "white", "linewidth": 1.2} if filled else
                      {"facecolor": "none", "edgecolor": c, "linewidth": 1.8}))
    ax.set_xlabel("Predicted volatility (% a year)")
    ax.set_ylabel("Expected net return (% a year)")
    _style(ax)
    ax.legend(frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1))
    ax.set_title("Pareto front of class mixes: NSGA-II vs exact efficient frontier", loc="left", fontsize=12)
    _save(fig, save_dir, "pareto_front.png")


def plot_class_allocation_along_front(front_classes, front_vol_annual, selected_vol_annual, save_dir=None):
    """How the class mix changes from the lowest-risk to the highest-return end of the front."""
    order = np.argsort(front_vol_annual.to_numpy())
    x = front_vol_annual.to_numpy()[order] * 100
    cols = sorted(front_classes.columns)
    colors = class_colors(cols)
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.stackplot(x, *(front_classes[c].to_numpy()[order] * 100 for c in cols),
                 labels=cols, colors=[colors[c] for c in cols], edgecolor="white", linewidth=0.6)
    ax.axvline(selected_vol_annual * 100, color=SLATE, lw=1.5, ls="--")
    ax.annotate("selected", (selected_vol_annual * 100, 101), ha="center", fontsize=9, color=SLATE,
                annotation_clip=False)
    ax.set_xlim(x.min(), x.max())
    ax.set_ylim(0, 100)
    ax.set_xlabel("Predicted volatility of the front portfolio (% a year)")
    ax.set_ylabel("Class weight (%)")
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.legend(frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1))
    ax.set_title("Class allocation along the Pareto front", loc="left", fontsize=12, pad=18)
    _save(fig, save_dir, "class_allocation_along_front.png")


def plot_selected_allocation(class_table, lower, upper, save_dir=None):
    """Class weights of the compared portfolios (columns of class_table), side by side, over a light
    band from each class's lower to its upper bound (lower, upper: Series by class)."""
    classes, names = list(class_table.index), list(class_table.columns)
    y = np.arange(len(classes))
    h = 0.8 / len(names)
    fig, ax = plt.subplots(figsize=(10, 6))
    lo, hi = lower.loc[classes].to_numpy() * 100, upper.loc[classes].to_numpy() * 100
    ax.barh(y, hi - lo, left=lo, height=0.92, color=BAND, zorder=0, label="Allowed range")
    for j, name in enumerate(names):
        vals = class_table[name].to_numpy() * 100
        bars = ax.barh(y + (j - (len(names) - 1) / 2) * h, vals, height=h * 0.9, color=PORTFOLIO_COLOURS[name],
                       label=name, zorder=2)
        if j == 0:
            for b, v in zip(bars, vals, strict=True):
                ax.text(b.get_width() + 0.4, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center",
                        fontsize=8, color=SLATE, zorder=3)
    ax.set_yticks(y)
    ax.set_yticklabels(classes)
    ax.invert_yaxis()
    ax.set_xlabel("Weight (% of the whole portfolio)")
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(True, axis="x", color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.legend(frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1))
    ax.set_title("Class allocation of the selected portfolio", loc="left", fontsize=12)
    _save(fig, save_dir, "selected_class_allocation.png")
