"""Charts for the switching plan (notebook 11). Your current holdings are dark slate, as your current
portfolio is in notebook 10; the portfolio after the switch takes the first palette colour.
Purchases are blue and sales red, the two poles of the palette."""
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.patches import Patch
from matplotlib.ticker import FuncFormatter

from src.optimization.optimization_plots import GRID, PALETTE, SLATE

BUY, SELL = PALETTE[0], PALETTE[7]


def _finish(fig, ax, title, filename, save_dir):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(True, axis="x", color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.set_title(title, loc="left", fontsize=12)
    fig.tight_layout()
    if save_dir is not None:
        fig.savefig(save_dir / filename, dpi=150, bbox_inches="tight")
    plt.show()


def plot_class_weights(class_table, save_dir=None):
    """Class weights (%) now and after the switch, with the value at the end of each bar."""
    classes = list(class_table.index)
    y = np.arange(len(classes))
    fig, ax = plt.subplots(figsize=(10, 0.75 * len(classes) + 1.5))
    for j, (column, colour, label) in enumerate([("Now", SLATE, "Now"), ("After", PALETTE[0], "After the switch")]):
        values = class_table[column].to_numpy() * 100
        bars = ax.barh(y + (j - 0.5) * 0.38, values, height=0.34, color=colour, label=label)
        for bar, value in zip(bars, values, strict=True):
            ax.text(bar.get_width() + 0.3, bar.get_y() + bar.get_height() / 2, f"{value:.1f}%", va="center",
                    fontsize=8, color=SLATE)
    ax.set_yticks(y)
    ax.set_yticklabels(classes)
    ax.invert_yaxis()
    ax.set_xlabel("Share of the modelled value (%)")
    ax.legend(frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1))
    _finish(fig, ax, "Class weights now and after the switch", "class_weights_now_after.png", save_dir)


def plot_class_trades(class_table, save_dir=None):
    """Trades per class in EUR: its sales to the left in red, its purchases to the right in blue (a
    class can have both, as its assets move to their weights), and the money kept for purchases you
    place yourself (e.g. the Stocks amount for Project 2) as a hatched outline. Bond (the cash) and
    RealEstate have no trade and are left out."""
    t = class_table[["Sold_EUR", "Bought_EUR", "Kept_for_Purchases_EUR"]].dropna()
    t = t[t.sum(axis=1) > 0]
    if t.empty:
        print("no trades to plot")
        return
    t = t.loc[(t["Bought_EUR"] + t["Kept_for_Purchases_EUR"] - t["Sold_EUR"]).sort_values().index]
    sold, bought, kept = (t[c].to_numpy() for c in t.columns)
    y = np.arange(len(t))
    fig, ax = plt.subplots(figsize=(10, 0.6 * len(t) + 1.8))
    s, b, k = sold > 0, bought > 0, kept > 0                    # no zero-width bars
    ax.barh(y[s], -sold[s], height=0.6, color=SELL)
    ax.barh(y[b], bought[b], height=0.6, color=BUY)
    ax.barh(y[k], kept[k], left=bought[k], height=0.6, facecolor="white", edgecolor=BUY, hatch="///", linewidth=1.2)
    span = max(sold.max(), (bought + kept).max())
    for yi, out, into in zip(y, sold, bought + kept, strict=True):
        if out > 0:
            ax.text(-out - 0.01 * span, yi, f"{-out:,.0f}", va="center", ha="right", fontsize=8, color=SLATE)
        if into > 0:
            ax.text(into + 0.01 * span, yi, f"{into:,.0f}", va="center", ha="left", fontsize=8, color=SLATE)
    ax.axvline(0, color=SLATE, lw=0.8)
    ax.set_yticks(y)
    ax.set_yticklabels(t.index)
    ax.set_xlim(-1.15 * span if sold.max() > 0 else 0, 1.15 * span if (bought + kept).max() > 0 else 0)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:,.0f}"))
    ax.set_xlabel("Trade (EUR): sales < 0 < purchases")
    handles = [Patch(color=BUY, label="Buy"), Patch(color=SELL, label="Sell")]
    if k.any():
        handles.append(Patch(facecolor="white", edgecolor=BUY, hatch="///", label="Kept for purchases you place"))
    ax.legend(handles=handles, frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1))
    _finish(fig, ax, "Trades of the switch by class", "trades_by_class.png", save_dir)
