"""The what-if simulation: the risk dashboard with one more asset. It works in a folder of its own,
data/simulation, on copies of your files, so your files and the results of the notebooks never see the asset."""
import shutil
from datetime import datetime

import pandas as pd

from src.app import pipeline, runner
from src.config import ASSET_CLASS_DIR, DATA_DIR, MARKET_DATA_DIR, MIN_HISTORY_YEARS

FOLDER = DATA_DIR / "simulation"
POSITIONS = FOLDER / "positions.csv"               # your positions and the asset
MAPPER = FOLDER / "ticker_mapper.csv"              # your ticker mapper and the asset
ASSET = FOLDER / "asset.csv"                       # the asset's mapper row alone: only its prices are downloaded
PRICES = FOLDER / "market_data"
DASHBOARD = FOLDER / "charts" / "Master_Risk_Dashboard.html"
INFO = FOLDER / "simulation.json"                  # name and amount of the simulated asset


def steps(name, ticker, asset_class, isin, amount, price):
    """The steps of a simulation for ui.run_steps. Like notebook 03 they build no equal-weight indices. The cash and
    real estate series are the ones notebook 03 last wrote: real estate is random, so a new one would change the
    dashboard by itself."""
    return [("Copy of your files", "app.simulation", "copy_files", (name, ticker, asset_class, isin, amount, price)),
            (f"Prices of {ticker}", "app.simulation", "fetch_prices", (ticker,)),
            ("Asset class files", "app.simulation", "build_asset_classes", ()),
            ("Risk dashboard", "app.simulation", "build_dashboard", ())]


def copy_files(name, ticker, asset_class, isin, amount, price):
    """A new simulation folder: positions and ticker mapper with the asset added, the saved prices and the asset
    class files of notebook 03."""
    if not (ASSET_CLASS_DIR.is_dir() and any(ASSET_CLASS_DIR.glob("*.csv"))):
        raise FileNotFoundError("The asset class files are missing: run notebook 03 first.")
    clear()
    shutil.copytree(ASSET_CLASS_DIR, FOLDER / "Asset class")
    shutil.copytree(MARKET_DATA_DIR, PRICES)
    position = {"ISIN": isin, "Security Name": name, "Last Bought Date": f"{datetime.today():%Y-%m-%d}",
                "Current Quantity": amount / price, "Average Buy Price (EUR)": price, "Current Price (EUR)": price,
                "Native Currency": "EUR", "Sector": "Simulated", "Industry": "Simulated", "Country": "Simulated",
                "Unrealized PnL (EUR)": 0.0}
    asset = pd.DataFrame([{"ISIN": isin, "Security Name": name, "yfinance_tickters": ticker,
                           "asset_class": asset_class}])
    pd.concat([pd.read_csv(pipeline.POSITIONS), pd.DataFrame([position])]).to_csv(POSITIONS, index=False)
    pd.concat([pd.read_csv(pipeline.MAPPER), asset]).to_csv(MAPPER, index=False)
    asset.to_csv(ASSET, index=False)
    runner.write_json(INFO, {"name": name, "amount": amount})


def fetch_prices(ticker):
    """Downloads the asset's prices; stops if there are none or too few for the asset class files, as the dashboard
    would then not include the asset."""
    from src.data.market_data_engine import update_and_fetch_market_data
    update_and_fetch_market_data(PRICES, ASSET)
    path = PRICES / f"{ticker}.csv"
    if not path.exists():
        raise ValueError(f"No prices were saved for {ticker}: the lines above say why.")
    first = pd.to_datetime(pd.read_csv(path)["Date"]).min()
    if first > pd.Timestamp.today().normalize() - pd.DateOffset(years=MIN_HISTORY_YEARS):
        raise ValueError(f"{ticker} has prices only since {first:%d %b %Y}. Assets with less than {MIN_HISTORY_YEARS} "
                         f"years of prices (MIN_HISTORY_YEARS in src/config.py) are left out of the risk dashboard.")
    print(f"{ticker}: prices since {first:%d %b %Y}")


def build_asset_classes():
    from src.data.asset_class_builder import consolidate_portfolio_data
    consolidate_portfolio_data(positions_path=POSITIONS, mapper_path=MAPPER, market_data_dir=PRICES,
                               output_dir=FOLDER / "Asset class", price_column="Adjusted close price")


def build_dashboard():
    from src.analytics.portfolio_analytics import run_portfolio_analytics
    run_portfolio_analytics(FOLDER, DASHBOARD.parent, POSITIONS, MAPPER)


def last():
    """The last finished simulation as {'name', 'amount'}; None if there is none."""
    return runner.read_json(INFO) if DASHBOARD.exists() else None


def clear():
    """Deletes the simulation folder."""
    if FOLDER.exists():
        shutil.rmtree(FOLDER)
