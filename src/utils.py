"""Rows that the what-if simulator adds to the positions and ticker mapper files, and their removal."""
import pandas as pd

from src.config import PROCESSED_DIR, CONFIG_DIR

P_PATH = PROCESSED_DIR / "Consolidated_Portfolio_Positions.csv"
M_PATH = CONFIG_DIR / "yfinance_ticker_mapper.csv"


def _is_simulation(df):
    """True for the rows the simulator added (column Is_Simulation set)."""
    if "Is_Simulation" not in df.columns:
        return pd.Series(False, index=df.index)
    return df["Is_Simulation"].astype(str).str.strip().str.lower().isin(["true", "1", "1.0"])


def read_clean_dataframe(file_path):
    """A CSV file without the simulator's rows; every other row is kept as it is. Empty if the file is missing."""
    if not file_path.exists():
        return pd.DataFrame()
    df = pd.read_csv(file_path)
    return df[~_is_simulation(df)]


def purge_simulations():
    """Removes the simulator's rows (and its Is_Simulation column) from the positions and ticker mapper files;
    True if there were any. A file without simulated rows is left untouched."""
    removed = False
    for path in (P_PATH, M_PATH):
        if path.exists():
            df = pd.read_csv(path)
            simulated = _is_simulation(df)
            if simulated.any():
                df[~simulated].drop(columns="Is_Simulation").to_csv(path, index=False)
                removed = True
    return removed
