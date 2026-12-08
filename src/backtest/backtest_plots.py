"""Plots for the walk-forward backtest (notebook 10).

Every approach keeps the same colour in every chart (its position in APPROACHES). In charts that
compare rebalancing styles, the first style (bands) is drawn solid / filled and the second
(monthly) dashed / hollow, so colour always means approach and line style always means
rebalancing. The two time-series charts are interactive HTML files: click a name in the legend to
hide or show it, double-click to show only that one, or use the buttons; drag to zoom,
double-click the plot to reset. They open offline in any browser.
"""
import matplotlib.pyplot as plt
import numpy as np
import plotly.graph_objects as go
from matplotlib.lines import Line2D

from src.optimization.optimization_plots import PALETTE, SLATE, GRID


def _style(ax):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(True, axis="y", color=GRID, lw=0.8)
    ax.set_axisbelow(True)


def _legend_outside(ax, **kwargs):
    ax.legend(frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1), **kwargs)


def _label(approach, style):
    return f"{approach} · {style.lower()}"


def _line_styles(columns):
    """Colour per approach and dash per rebalancing style for (Approach, Rebalancing) columns,
    both in order of first appearance."""
    approaches = list(dict.fromkeys(columns.get_level_values(0)))
    styles = list(dict.fromkeys(columns.get_level_values(1)))
    colour = {a: PALETTE[i] for i, a in enumerate(approaches)}
    dash = {s: "solid" if j == 0 else "dash" for j, s in enumerate(styles)}
    return colour, dash


def _finish_interactive(fig, title, y_title, filename, save_dir, y_suffix=""):
    """Shared layout (legend outside, Show all / Hide all buttons), HTML file and notebook display."""
    n = len(fig.data)                                    # the buttons switch every trace, markers included
    fig.update_layout(
        template="simple_white", height=560, title=dict(text=title, x=0.01, xanchor="left"),
        hovermode="x unified",
        xaxis=dict(showgrid=False),
        yaxis=dict(title=y_title, ticksuffix=y_suffix, showgrid=True, gridcolor=GRID,
                   zeroline=True, zerolinecolor=SLATE),
        legend=dict(x=1.02, y=1, xanchor="left", yanchor="top",
                    title=dict(text="click: hide / show<br>double-click: only this one")),
        updatemenus=[dict(type="buttons", direction="left", x=1.02, xanchor="left", y=0.0, yanchor="top",
                          showactive=False,
                          buttons=[dict(label="Show all", method="restyle", args=[{"visible": [True] * n}]),
                                   dict(label="Hide all", method="restyle", args=[{"visible": ["legendonly"] * n}])])],
    )
    if save_dir is not None:
        fig.write_html(save_dir / filename, include_plotlyjs=True)
    fig.show()


def plot_wealth(wealth, title, filename, save_dir=None):
    """Interactive chart of the daily value after a hypothetical sale and tax (EUR).
    wealth: dates x (Approach, Rebalancing) columns."""
    colour, dash = _line_styles(wealth.columns)
    fig = go.Figure()
    for approach, style in wealth.columns:
        fig.add_trace(go.Scatter(x=wealth.index, y=wealth[(approach, style)], name=_label(approach, style),
                                 mode="lines", line=dict(color=colour[approach], width=1.8, dash=dash[style]),
                                 hovertemplate="%{y:,.0f} EUR"))
    _finish_interactive(fig, title, "Value after selling and tax (EUR)", filename, save_dir)


def plot_drawdowns(wealth, title, filename, save_dir=None):
    """Interactive chart of the drop from the previous peak (%), after tax.
    wealth: dates x (Approach, Rebalancing) columns. The legend shows each line's maximum drawdown
    and a dot marks its deepest point; line and dot switch on and off together."""
    dd = (wealth / wealth.cummax() - 1) * 100
    colour, dash = _line_styles(dd.columns)
    fig = go.Figure()
    for approach, style in dd.columns:
        series, name = dd[(approach, style)], _label(approach, style)
        day, depth = series.idxmin(), series.min()
        fig.add_trace(go.Scatter(x=dd.index, y=series, name=f"{name}  (max {depth:.1f}%)", legendgroup=name,
                                 mode="lines", line=dict(color=colour[approach], width=1.8, dash=dash[style]),
                                 hovertemplate="%{y:.1f}%"))
        fig.add_trace(go.Scatter(x=[day], y=[depth], legendgroup=name, showlegend=False, mode="markers",
                                 marker=dict(color=colour[approach], size=9, line=dict(color="white", width=1.5)),
                                 hovertemplate=f"max drawdown {depth:.1f}%<extra>{name}</extra>"))
    _finish_interactive(fig, title, "Drawdown after tax (%)", filename, save_dir, y_suffix="%")


def plot_start_date_sharpe(summary, approaches, winner, save_dir=None):
    """Scenario B: Sharpe ratio across start dates for every combination. The line runs from the
    worst to the best start date, the dot is the median (the winner rule); filled = first
    rebalancing style, hollow = second. summary: start_date_summary, indexed by (Approach,
    Rebalancing); winner: the winning (Approach, Rebalancing)."""
    styles = list(dict.fromkeys(summary.index.get_level_values(1)))
    rows = [(a, s) for a in approaches for s in styles]
    gap = len(styles) + 0.8                              # space between approaches
    y = {(a, s): i * gap + j for i, a in enumerate(approaches) for j, s in enumerate(styles)}

    fig, ax = plt.subplots(figsize=(11, 0.42 * len(rows) + 1.6))
    for (approach, style), pos in y.items():
        row, colour = summary.loc[(approach, style)], PALETTE[approaches.index(approach)]
        filled = style == styles[0]
        ax.plot([row["Worst_Sharpe"], row["Best_Sharpe"]], [pos, pos], color=colour, lw=2, alpha=0.45,
                solid_capstyle="round")
        ax.scatter(row["Median_Sharpe"], pos, s=60, zorder=3, linewidths=1.8, edgecolors=colour,
                   facecolors=colour if filled else "white")
        ax.annotate(f"{row['Median_Sharpe']:.2f}", (row["Median_Sharpe"], pos), xytext=(0, 6),
                    textcoords="offset points", ha="center", va="bottom", fontsize=8.5, color=SLATE)
    ax.set_yticks([y[r] for r in rows])
    ax.set_yticklabels([_label(*r) + ("  (winner)" if r == tuple(winner) else "") for r in rows])
    for tick, r in zip(ax.get_yticklabels(), rows):
        tick.set_fontweight("bold" if r == tuple(winner) else "normal")
    ax.invert_yaxis()
    ax.axvline(0, color=SLATE, lw=0.8)
    for side in ("top", "right", "left"):
        ax.spines[side].set_visible(False)
    ax.tick_params(axis="y", length=0)
    ax.grid(True, axis="x", color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.set_xlabel("Sharpe ratio after costs and tax")
    handles = [Line2D([], [], color=SLATE, lw=2, alpha=0.45, label="worst to best start date")] + [
        Line2D([], [], ls="", marker="o", ms=7, mew=1.8, color=SLATE, mfc=SLATE if j == 0 else "white",
               label=f"median, {s.lower()}") for j, s in enumerate(styles)]
    ax.legend(handles=handles, frameon=False, loc="upper left", bbox_to_anchor=(1.01, 1))
    ax.set_title("Scenario B: Sharpe ratio across start dates", loc="left", fontsize=12)
    fig.tight_layout()
    if save_dir is not None:
        fig.savefig(save_dir / "start_date_sharpe.png", dpi=150, bbox_inches="tight")
    plt.show()


def plot_window_returns(windows, approaches, save_dir=None):
    """Scenario A: after-tax return of each one-year window (y) by its start date (x),
    one line per approach."""
    r = windows.pivot(index="Start", columns="Approach", values="Return")[list(approaches)] * 100
    fig, ax = plt.subplots(figsize=(11, 5.5))
    for i, name in enumerate(r.columns):
        ax.plot(r.index, r[name], lw=2, marker="o", ms=4, color=PALETTE[i], label=name)
    ax.axhline(0, color=SLATE, lw=0.8)
    ax.set_xlabel("Start of the one-year holding window")
    ax.set_ylabel("Return after costs and tax (%)")
    _style(ax)
    _legend_outside(ax)
    ax.set_title("Scenario A: buy and hold, valued as if sold just over a year later", loc="left", fontsize=12)
    fig.tight_layout()
    if save_dir is not None:
        fig.savefig(save_dir / "window_returns.png", dpi=150, bbox_inches="tight")
    plt.show()


def plot_live_allocations(class_table, winner, save_dir=None):
    """Class weights (%) of every approach at the live date; the winning approach is marked in
    the legend."""
    classes, names = list(class_table.index), list(class_table.columns)
    y = np.arange(len(classes))
    h = 0.8 / len(names)
    fig, ax = plt.subplots(figsize=(11, 6.5))
    for j, name in enumerate(names):
        label = f"{name} (winner)" if name == winner else name
        ax.barh(y + (j - (len(names) - 1) / 2) * h, class_table[name].to_numpy() * 100, height=h * 0.9,
                color=PALETTE[j], label=label)
    ax.set_yticks(y)
    ax.set_yticklabels(classes)
    ax.invert_yaxis()
    ax.set_xlabel("Weight (%)")
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(True, axis="x", color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    _legend_outside(ax)
    ax.set_title("Live class allocation by approach", loc="left", fontsize=12)
    fig.tight_layout()
    if save_dir is not None:
        fig.savefig(save_dir / "live_class_allocation.png", dpi=150, bbox_inches="tight")
    plt.show()
