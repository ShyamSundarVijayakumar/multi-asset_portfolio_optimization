"""
Feature sets shared by notebooks 05-07.

Which engineered features the models use is decided by the data: notebook 05
drops, on every run, the fewest features needed so that no pair is correlated
above CORR_THRESHOLD, and saves the rest. Notebooks 06 and 07 then take the
engineered features still in that file (model_features), so they follow
notebook 05 automatically.
"""

# Every feature notebook 04 engineers (src/data/feature_engineering.py), in model order.
# These are the only candidates for model inputs; raw columns (Close, Volume, OBV, ...) never are.
ENGINEERED_FEATURES = [
    "Log_Return_1D", "Log_Return_5D", "Log_Return_20D", "Log_Return_60D",
    "RSI14", "MACD", "MACD_Signal", "MACD_Histogram",
    "SMA20_Ratio", "SMA60_Ratio", "EMA20_Ratio", "EMA50_Ratio",
    "Volatility_20D", "Volatility_60D", "Bollinger_Width", "Max_Drawdown_60D",
    "Volume_Change", "Relative_Volume", "OBV_Z_Score",
]

# Pairs with Spearman |rho| above this lose one member in notebook 05
CORR_THRESHOLD = 0.90

# Never dropped: later notebooks compute with them (targets, covariance, shrinkage weights, backtest)
PROTECTED_FEATURES = ["Log_Return_1D", "Volatility_20D"]

# Always dropped in notebook 05: raw prices at the same level as Close (Close stays for the targets)
RAW_PRICE_DUPLICATES = ["Open", "High", "Low"]

# Volume-based features: missing by design for Bond, RealEstate and the synthetic ETF
VOLUME_FEATURES = ["Volume_Change", "Relative_Volume", "OBV_Z_Score"]


def model_features(df) -> list:
    """The engineered features still in df, in model order (notebook 05 has dropped the redundant ones)."""
    return [f for f in ENGINEERED_FEATURES if f in df.columns]
