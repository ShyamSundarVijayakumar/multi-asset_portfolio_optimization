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


def plot_trades(targets, save_dir=None):
    """Trade per asset in EUR: purchases to the right in blue, sales to the left in red; assets
    without a trade are left out."""
    moved = targets[targets["Trade_EUR"] != 0].sort_values("Trade_EUR")
    if moved.empty:
        print("no trades to plot")
        return
    values = moved["Trade_EUR"].to_numpy()
    labels = [f"{ticker} · {name}" if isinstance(name, str) else ticker
              for ticker, name in zip(moved.index, moved["Security_Name"], strict=True)]
    fig, ax = plt.subplots(figsize=(10, 0.28 * len(moved) + 1.8))
    ax.barh(np.arange(len(moved)), values, height=0.7, color=np.where(values > 0, BUY, SELL))
    ax.axvline(0, color=SLATE, lw=0.8)
    ax.set_yticks(np.arange(len(moved)))
    ax.set_yticklabels(labels, fontsize=8)
    ax.set_ylim(-0.7, len(moved) - 0.3)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:,.0f}"))
    ax.set_xlabel("Trade (EUR): sale < 0 < purchase")
    ax.legend(handles=[Patch(color=BUY, label="Buy"), Patch(color=SELL, label="Sell")], frameon=False,
              loc="upper left", bbox_to_anchor=(1.01, 1))
    _finish(fig, ax, "Trades of the switch by asset", "trades_by_asset.png", save_dir)
