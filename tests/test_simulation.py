"""The what-if simulation: it includes the new asset, changes no file outside its own folder, and stops when the
asset has no prices or too few."""
import numpy as np
import pandas as pd
import pytest

import src.app.pipeline as pipeline
import src.app.simulation as simulation
import src.data.market_data_engine as engine

TODAY = pd.Timestamp.today().normalize()


def prices(seed, years=6):
    dates = pd.bdate_range(TODAY - pd.DateOffset(years=years), TODAY)
    steps = np.random.default_rng(seed).normal(0.0003, 0.01, len(dates))
    return pd.DataFrame({"Close": 100 * np.exp(steps.cumsum())}, index=pd.DatetimeIndex(dates, name="Date"))


class FakeTicker:
    """Yahoo Finance with the assets NEW (6 years of prices), YOUNG (1 year) and no others."""
    asked = []

    def __init__(self, symbol):
        self.symbol, self.info = symbol, {"currency": "USD"}

    def history(self, start=None, auto_adjust=True):
        FakeTicker.asked.append(self.symbol)
        years = {"NEW": 6, "YOUNG": 1}.get(self.symbol)
        return prices(9, years).tz_localize("UTC") if years else pd.DataFrame()


@pytest.fixture
def project(tmp_path, monkeypatch):
    """Two stocks, cash and real estate as notebook 03 leaves them, in a temporary folder."""
    real, classes, market = tmp_path / "real", tmp_path / "real" / "classes", tmp_path / "real" / "market"
    classes.mkdir(parents=True)
    market.mkdir()
    pd.DataFrame({"ISIN": ["XX1", "XX2"], "Security Name": ["Alpha", "Beta"], "Current Quantity": [10.0, 5.0],
                  "Current Price (EUR)": [100.0, 100.0]}).to_csv(real / "positions.csv", index=False)
    pd.DataFrame({"ISIN": ["XX1", "XX2"], "Security Name": ["Alpha", "Beta"], "yfinance_tickters": ["AAA", "BBB"],
                  "asset_class": "Equity (Stock)"}).to_csv(real / "mapper.csv", index=False)
    for seed, ticker in enumerate(["AAA", "BBB"]):
        prices(seed).rename(columns={"Close": "Adjusted close price"}).to_csv(market / f"{ticker}.csv")
    pd.DataFrame({"date": [f"{day:%d/%m/%Y}" for day in prices(5).index], "rate": 1.1}).to_csv(
        market / "EURUSD.csv", index=False)
    for name, seed in [("bonds", 3), ("real_estate", 4)]:
        prices(seed)["Close"].pct_change().fillna(0).to_frame("Daily_Return_EUR").to_csv(classes / f"{name}.csv")
    for module, name, value in [
            (pipeline, "POSITIONS", real / "positions.csv"), (pipeline, "MAPPER", real / "mapper.csv"),
            (simulation, "ASSET_CLASS_DIR", classes), (simulation, "MARKET_DATA_DIR", market)]:
        monkeypatch.setattr(module, name, value)
    folder = tmp_path / "simulation"
    for name in ["POSITIONS", "MAPPER", "ASSET", "PRICES", "DASHBOARD", "INFO"]:
        monkeypatch.setattr(simulation, name, folder / getattr(simulation, name).relative_to(simulation.FOLDER))
    monkeypatch.setattr(simulation, "FOLDER", folder)
    monkeypatch.setattr(engine.yf, "Ticker", FakeTicker)
    monkeypatch.setattr(engine.time, "sleep", lambda seconds: None)
    FakeTicker.asked = []
    return real


def run(ticker):
    for _, _, function, args in simulation.steps("Gamma", ticker, "Equity (Stock)", "XX9", 1500.0, 50.0):
        getattr(simulation, function)(*args)


def snapshot(folder):
    return {path: (path.read_bytes(), path.stat().st_mtime_ns) for path in folder.rglob("*") if path.is_file()}


def test_the_simulation_includes_the_asset_and_changes_none_of_your_files(project):
    before = snapshot(project)
    assert simulation.last() is None
    run("NEW")
    assert snapshot(project) == before
    stocks = pd.read_csv(simulation.FOLDER / "Asset class" / "Equity_Stock_Consolidated.csv")
    assert list(stocks.columns) == ["Date", "AAA", "BBB", "NEW"]
    assert "NEW" in simulation.DASHBOARD.read_text(encoding="utf-8")
    assert simulation.last() == {"name": "Gamma", "amount": 1500.0}
    assert set(FakeTicker.asked) == {"EURUSD=X", "NEW"}                 # only the asset's prices are downloaded
    simulation.clear()
    assert simulation.last() is None and snapshot(project) == before


@pytest.mark.parametrize("ticker, message", [("YOUNG", "has prices only since"), ("NONE", "No prices were saved")])
def test_an_asset_without_enough_prices_stops_the_simulation(project, ticker, message):
    before = snapshot(project)
    with pytest.raises(ValueError, match=message):
        run(ticker)
    assert simulation.last() is None and snapshot(project) == before
