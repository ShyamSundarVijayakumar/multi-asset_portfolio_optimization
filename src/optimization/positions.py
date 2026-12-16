"""Current holdings from Consolidated_Portfolio_Positions.csv (PROCESSED_DIR).

Used for the RealEstate weight in notebook 09, and for the portfolio value and the weights of
the "Current portfolio" in notebook 10, so they follow the real portfolio automatically when
the file is updated.
"""
import pandas as pd

REAL_ESTATE_LABEL = "real estate"      # value in the ISIN or Security Name column
NUMERIC_COLS = ["Current Quantity", "Average Buy Price (EUR)", "Current Price (EUR)", "Unrealized PnL (EUR)"]


def load_positions(path):
    """Positions with Value_EUR = Current Quantity x Current Price (EUR) per row."""
    pos = pd.read_csv(path)
    missing = [c for c in ["ISIN", "Security Name"] + NUMERIC_COLS if c not in pos.columns]
    assert not missing, f"missing columns in {path.name}: {missing}"
    for col in NUMERIC_COLS:
        values = pd.to_numeric(pos[col], errors="coerce")
        bad = pos.loc[values.isna(), "Security Name"].tolist()
        assert not bad, f"non-numeric '{col}' for: {bad}"
        pos[col] = values
    pos["Value_EUR"] = pos["Current Quantity"] * pos["Current Price (EUR)"]
    assert (pos["Value_EUR"] >= 0).all(), "negative position value"
    return pos


def is_real_estate(pos):
    """Rows whose ISIN or Security Name is 'real estate' (case and spaces ignored)."""
    label = lambda col: pos[col].astype(str).str.strip().str.lower() == REAL_ESTATE_LABEL
    return label("ISIN") | label("Security Name")


def portfolio_value(pos):
    """Total value of all positions in EUR."""
    return float(pos["Value_EUR"].sum())


def real_estate_weight(pos, decimals=3):
    """RealEstate value / total value, rounded."""
    mask = is_real_estate(pos)
    assert mask.any(), f"no row with ISIN or Security Name '{REAL_ESTATE_LABEL}'"
    return round(float(pos.loc[mask, "Value_EUR"].sum()) / portfolio_value(pos), decimals)


def pnl_gap(pos):
    """Largest difference (EUR) between the file's Unrealized PnL and
    Current Quantity x (Current Price - Average Buy Price). Near 0 means the
    quantity and price columns are read as intended."""
    implied = pos["Current Quantity"] * (pos["Current Price (EUR)"] - pos["Average Buy Price (EUR)"])
    return float((implied - pos["Unrealized PnL (EUR)"]).abs().max())


def position_tickers(pos, mapper):
    """Pipeline ticker of every position, linked the way notebook 03 builds the asset classes: by
    ISIN, else by Security Name (crypto and hand-entered assets often have no real ISIN). NaN where
    the mapper has neither."""
    ticker_col = "yfinance_tickters" if "yfinance_tickters" in mapper.columns else "yfinance_tickers"
    by_isin = mapper.dropna(subset=["ISIN"]).set_index("ISIN")[ticker_col].to_dict()
    by_name = mapper.dropna(subset=["Security Name"]).set_index("Security Name")[ticker_col].to_dict()
    return pos["ISIN"].astype(str).str.strip().map(by_isin).fillna(pos["Security Name"].map(by_name))


def current_weights(pos, mapper, classes, fixed_class_weights, cash_class="Bond"):
    """Today's weight of every pipeline ticker in the current holdings (the "Current portfolio"
    of notebook 10), linked as in the risk dashboard: a position the ticker mapper links to a
    pipeline ticker (position_tickers) counts for that ticker; uninvested broker cash (ISIN cash_...)
    and bonds entered by hand (ISIN bonds_...) count for `cash_class`, the cash series (split
    equally if it has several tickers); real estate keeps the fixed class weight that every
    approach uses. Positions the pipeline does not model (not in the mapper, or a ticker without
    enough history) are left out and the other weights are scaled up to fill their place.

    Returns the weights (Series in the order of `classes`, summing to 1) and the left-out
    positions with their share of the total value (largest first)."""
    isin = pos["ISIN"].astype(str).str.strip()
    ticker = position_tickers(pos, mapper)
    fixed = classes.index[classes.isin(list(fixed_class_weights))]
    real_estate = is_real_estate(pos)
    modelled = ticker.isin(classes.index.difference(fixed)) & ~real_estate
    label = isin.str.lower()
    cash = ~modelled & ~real_estate & (label.str.startswith("cash") | label.str.contains("bonds"))
    cash_tickers = classes.index[classes == cash_class]
    assert not cash.any() or len(cash_tickers), f"cash or bonds are held, but no ticker is in class {cash_class}"

    value = pos["Value_EUR"]
    held = pd.concat([value[modelled].groupby(ticker[modelled]).sum(),
                      pd.Series(value[cash].sum() / max(len(cash_tickers), 1), index=cash_tickers)])
    held = held.groupby(level=0).sum().reindex(classes.index, fill_value=0.0)
    assert held.sum() > 0, "no current position links to a pipeline ticker"

    fixed_w = pd.Series(0.0, index=classes.index)
    for cls, w in fixed_class_weights.items():
        members = classes.index[classes == cls]
        fixed_w[members] = w / len(members)
    weights = held / held.sum() * (1.0 - fixed_w.sum()) + fixed_w
    assert (weights >= 0).all() and abs(weights.sum() - 1.0) < 1e-9, "current weights must be >= 0 and sum to 1"

    out = ~(modelled | cash | real_estate)
    left_out = pos.loc[out, ["ISIN", "Security Name"]].assign(Share=value[out] / portfolio_value(pos))
    return weights, left_out.sort_values("Share", ascending=False).reset_index(drop=True)
