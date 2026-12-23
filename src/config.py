"""
Central configuration file for Hybrid ML + Multi-Objective Portfolio Optimization
"""

from pathlib import Path
import os
from dotenv import load_dotenv
# Load environment variables
load_dotenv()

# =============================================================================
# Project Directories
# =============================================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_ROOT / "data"
PROCESSED_DIR = DATA_DIR / "processed"
ASSET_CLASS_DIR = PROCESSED_DIR / "Asset class"
CHARTS_DIR = DATA_DIR / "charts"
FEATURE_DIR = DATA_DIR / "features"
CONFIG_DIR = PROJECT_ROOT / "config"
RAW_DIR = DATA_DIR / "raw"
MARKET_DATA_DIR = RAW_DIR / "market_data_for_risk_analysis"

# Create directories if they don't exist
PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
CHARTS_DIR.mkdir(parents=True, exist_ok=True)
FEATURE_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_DIR.mkdir(parents=True, exist_ok=True)

# =============================================================================
# Processed Files
# =============================================================================

FILES = {
    "stocks": ASSET_CLASS_DIR / "Equity_Stock_Consolidated.csv",
    "etfs": ASSET_CLASS_DIR / "ETF_Consolidated.csv",
    "crypto": ASSET_CLASS_DIR / "Cryptocurrency_Consolidated.csv",
    "commodities": ASSET_CLASS_DIR / "Commodity_Consolidated.csv",
    "bond": ASSET_CLASS_DIR / "bonds.csv",
    "real_estate": ASSET_CLASS_DIR / "real_estate.csv",
}

# =============================================================================
# Manually Entered Assets & Broker Cash
# =============================================================================

# Personal values are read from the .env file, never written in the code:
#   LOCAL_CURRENCY      currency of assets in portfolio_platform5_input.csv that are valued in a local
#                       currency; their EUR rate on the purchase date is in the column eur<currency>_rate
#   LOCAL_COUNTRY       country shown for those assets
#   GOLD_PURITY_KARAT   purity of physical gold (24 = pure gold)
#   METAL_PRICE_FACTOR  local price of physical gold and silver relative to the world price (taxes, premiums)
LOCAL_CURRENCY = os.getenv("LOCAL_CURRENCY", "EUR").strip().upper()
LOCAL_COUNTRY = os.getenv("LOCAL_COUNTRY", "Unknown").strip()
GOLD_PURITY_KARAT = float(os.getenv("GOLD_PURITY_KARAT", "24"))
METAL_PRICE_FACTOR = float(os.getenv("METAL_PRICE_FACTOR", "1.0"))
LOCAL_FX_COLUMN = f"eur{LOCAL_CURRENCY.lower()}_rate"

# Interest (% a year) on uninvested broker cash. The bond asset class series (FILES["bond"])
# is this cash growing at this rate.
CASH_INTEREST_RATE = 3.5

# =============================================================================
# Prediction & Optimization Universe
# =============================================================================

# Assets with fewer years of prices are left out of the asset-class files (notebook 03) and so out of
# notebooks 04-10; they still appear in the dashboards. All assets are trimmed to their common date
# range, so a young asset (e.g. a recent IPO or spin-off) would otherwise shorten every asset's history.
MIN_HISTORY_YEARS = 4

# =============================================================================
# Yahoo Finance
# =============================================================================

YFINANCE_SLEEP = 1.0

# These will NOT be downloaded from YFinance.
SYNTHETIC_ETFS = os.getenv("Etf1_ticker")

# =============================================================================
# ETF Holdings
# =============================================================================

# A holdings file older than this many days is flagged in notebook 02 and the app: time to download a new one
ETF_REMINDER_DAYS = 90

# =============================================================================
# Output Files
# =============================================================================

YF_RAW_FILE = FEATURE_DIR / "yfinance_raw_features.parquet"
MASTER_FILE = FEATURE_DIR / "master_dataset.parquet"
