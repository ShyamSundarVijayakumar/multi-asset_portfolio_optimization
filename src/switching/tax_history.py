"""Tax history (notebook 11): replays every record of your platform input files the way a German
bank taxes it, so the switch starts from where you stand this year.

    lots      open purchase lots per asset and platform. Their cost includes the purchase fee, and
              fund lots carry the Vorabpauschalen already taxed; both lower the taxable gain of a sale
    sales     every sale, lot by lot (first in, first out per platform), with its taxable amount
    income    dividends and interest (before tax) and the yearly Vorabpauschale of funds
    years     per platform and year: the taxable stock and other amounts, the capital income after
              loss offsetting and the two loss pots carried into the next year

Records, their order and the FIFO matching are those of the engine of notebooks 01-03; the open
lots are checked against the engine's. Tax rules are those of src/backtest/taxes.py. A gain is the
proceeds after the sale fee minus the cost including the purchase fee and, for funds, minus the
Vorabpauschalen of the units sold; funds are taxed at their partial-exemption share.

Vorabpauschale (InvStG section 18), per fund unit held at the end of a year: the year's first price
x base rate x 0.7, capped at the year's price gain, minus the year's distributions, never below 0.
In the year of purchase it shrinks by 1/12 for each full month before the month of purchase. It
counts as income of the first working day of the next year. Prices come from the pipeline's daily
returns (which include distributions), anchored on a known price; a fund without them gets no
Vorabpauschale and is listed.

Not in the records, and so not counted: income at banks outside the input files (an override adds
it) and loss certificates requested in the past (an override names their years).
"""
from dataclasses import dataclass

import numpy as np
import pandas as pd

from src.backtest.taxes import HOLDING_YEARS, TAX_CATEGORIES, offset_losses
from src.data.portfolio_engine import (QTY_TOLERANCE, harmonise_isins, load_corrections, load_transactions,
                                       match_fifo, normalise_records)
from src.optimization.positions import is_real_estate, position_tickers

# Basiszins (InvStG section 18(4)), published by the BMF each January: add each new year's rate here.
# 2021 and 2022 were negative, so there was no Vorabpauschale.
BASE_RATES = {2018: 0.0087, 2019: 0.0052, 2020: 0.0007, 2021: 0.0, 2022: 0.0,
              2023: 0.0255, 2024: 0.0229, 2025: 0.0253, 2026: 0.0320}
VAP_SHARE = 0.7                           # the base return is 70% of the base rate
FUNDS = ("equity_etf", "mixed_fund", "other_fund")
TRADES = ("buy", "sell")
KEY = ["ISIN", "Security Name"]           # how the positions file names an asset
MAPPER_CLASS = {"Stocks": "stock", "ETF": "equity_etf", "Bond": "bond", "Crypto": "crypto",
                "Commodity": "commodity_etc", "RealEstate": "real_estate_direct"}
OTHER_BANKS = "Other banks"
OVERRIDE_NUMBERS = ["Stock_Loss_Pot_EUR", "Other_Loss_Pot_EUR", "Fee_per_Order_EUR", "Spread", "Capital_Income_EUR"]
OVERRIDE_NOTE = ("All optional; leave empty to use the values rebuilt from your records. Loss pots: the current "
                 "balances, if this platform shows them. Loss_Certificate_Years: years in which you requested a loss "
                 "certificate here, e.g. 2023;2024. Fee_per_Order_EUR: this platform's fee per single order, if it "
                 "is not the notebook's FEE_PER_TRADE. Spread: its bid-ask spread as a share, e.g. 0.01. "
                 "Capital_Income_EUR: income this year missing from the records.")
OTHER_BANKS_NOTE = ("Capital_Income_EUR: this year's interest and dividends at banks whose statements are not in the "
                    "input files (they use your allowance too). The other columns are not used in this row.")
_EPS = 1e-9


# ---- records, assets, categories --------------------------------------------------------------
def load_records():
    """The engine's records (the steps notebook 02 runs), its open positions per asset and
    platform, the platforms that have records, and the data issues it found."""
    issues = []
    corrections = load_corrections()
    records, applied = load_transactions(corrections)
    records = normalise_records(records, issues)
    records = harmonise_isins(records, corrections, applied)
    raw_active, _, _, _ = match_fifo(records, issues)
    return records, raw_active, sorted(records["broker"].unique()), issues


def asset_table(records, raw_active):
    """One row per asset (the engine's asset id) that was ever traded or paid a dividend: the
    ISIN and Security Name of its position (as consolidate_positions names it), or of its first
    record for assets no longer held, and whether it is held."""
    rows = records[records["type"].isin(TRADES + ("rights_sale", "dividend"))]
    first = rows.groupby("asset_id", sort=True).agg(ISIN=("isin", "first"), Name=("security_name", "first"))
    table = pd.DataFrame({"ISIN": first["ISIN"].where(first["ISIN"].notna(), "Unknown").astype(str),
                          "Security Name": first["Name"].map(
                              lambda n: str(n).replace("_", " ") if pd.notna(n) else "Unknown")},
                         index=first.index)
    held = pd.DataFrame(raw_active).groupby("Asset_ID")[KEY].first() if raw_active else pd.DataFrame(columns=KEY)
    both = held.index.intersection(table.index)
    table.loc[both, KEY] = held.loc[both, KEY].to_numpy()
    table["Held"] = table.index.isin(held.index)
    table.index.name = "Asset_ID"
    return table


def _mapper_lookup(frame, mapper, column):
    """A mapper column for every row of frame: by ISIN, else by Security Name (as notebook 03)."""
    if column not in mapper.columns:
        return pd.Series(np.nan, index=frame.index)
    by_isin = mapper.dropna(subset=["ISIN"]).set_index("ISIN")[column].to_dict()
    by_name = mapper.dropna(subset=["Security Name"]).set_index("Security Name")[column].to_dict()
    return frame["ISIN"].astype(str).str.strip().map(by_isin).fillna(frame["Security Name"].map(by_name))


def asset_categories(assets, mapper, classes, tax_category):
    """Tax category of every asset, and its source:
        rule                 crypto (the parsers' 'Crypto currency' ISINs), physical gold or silver,
                             real estate and bonds entered by hand
        tax_classification   its pipeline ticker's category (notebook 10's file)
        mapper               the mapper's asset_class: Stocks, ETF (equity ETF), Bond, Crypto,
                             Commodity (ETC), RealEstate
        assumed stock        none of these: add the asset to the mapper with its asset_class"""
    label = assets["ISIN"].astype(str).str.strip().str.lower()
    name = assets["Security Name"].astype(str).str.lower()
    metal = label.isin(["gc=f", "si=f"]) | name.str.contains("physical gold|physical silver", regex=True)
    rule = pd.Series(np.select([label.str.startswith("crypto currency"), metal, is_real_estate(assets),
                                label.str.contains("bonds")],
                               ["crypto", "gold_physical", "real_estate_direct", "bond"], ""), index=assets.index)
    ticker = position_tickers(assets, mapper)
    by_ticker = ticker.map(tax_category).where(ticker.isin(classes.index))
    by_class = _mapper_lookup(assets, mapper, "asset_class").map(MAPPER_CLASS)
    category = rule.where(rule != "").fillna(by_ticker).fillna(by_class).fillna("stock")
    source = np.select([rule != "", by_ticker.notna(), by_class.notna()],
                       ["rule", "tax_classification", "mapper"], "assumed stock")
    return pd.DataFrame({"Ticker": ticker, "Category": category, "Source": source}, index=assets.index)


# ---- fund prices and the Vorabpauschale ---------------------------------------------------------
def fund_prices(assets, categories, features, positions, records):
    """Daily price (EUR) of every fund whose pipeline ticker has daily returns in features: the
    cumulative returns, anchored on the positions file's price at the last return date (funds
    held) or on the last trade price at its date (funds sold). Returns {asset id: Series}."""
    returns = features.pivot_table(index="Date", columns="Ticker", values="Log_Return_1D").sort_index()
    price_now = positions.drop_duplicates(KEY).set_index(KEY)["Current Price (EUR)"]
    trades = records[records["type"].isin(TRADES)].sort_values("date", kind="stable")
    paths = {}
    for asset in categories.index[categories["Category"].isin(FUNDS)]:
        ticker = categories.at[asset, "Ticker"]
        if pd.isna(ticker) or ticker not in returns.columns:
            continue
        level = returns[ticker].dropna().cumsum()
        key = tuple(assets.loc[asset, KEY])
        if assets.at[asset, "Held"] and key in price_now.index:
            when, price = level.index[-1], float(price_now[key])
        else:
            mine = trades[(trades["asset_id"] == asset) & (trades["date"] >= level.index[0])]
            if mine.empty:
                continue
            last = mine.iloc[-1]
            when, price = level.index[level.index <= last["date"]][-1], float(last["price"])
        paths[asset] = price * np.exp(level - level[when])
    return paths


def vap_per_unit(path, year, distributions_per_unit):
    """Vorabpauschale per fund unit held all year, or None where the prices do not cover the year
    (first price after 10 January or last before 20 December)."""
    rate = BASE_RATES.get(year)
    assert rate is not None, f"no base rate for {year}: add it to BASE_RATES in src/switching/tax_history.py"
    prices = path[path.index.year == year]
    if prices.empty or prices.index[0] > pd.Timestamp(year, 1, 10) or prices.index[-1] < pd.Timestamp(year, 12, 20):
        return None
    start, end = float(prices.iloc[0]), float(prices.iloc[-1])
    return max(0.0, min(start * rate * VAP_SHARE, end - start) - distributions_per_unit)


# ---- the replay ---------------------------------------------------------------------------------
def _replay_group(group, category, path, this_year):
    """One record group (an asset on one platform), matched first in, first out like the engine.
    Returns its open lots, sales and income rows, and the years whose Vorabpauschale lacked prices."""
    asset, platform = group["asset_id"].iloc[0], group["broker"].iloc[0]
    regime, pot, share = TAX_CATEGORIES[category]
    years_held = HOLDING_YEARS.get(category)
    fund = category in FUNDS
    queue, paid, sales, income, missing = [], {}, [], [], []

    def year_end(year):
        units = sum(lot["qty"] for lot in queue)
        if not fund or units <= _EPS or year < min(BASE_RATES) or BASE_RATES.get(year, 1.0) == 0.0:
            return
        per_unit = None if path is None else vap_per_unit(path, year, paid.get(year, 0.0) / units)
        if per_unit is None:
            missing.append(year)
            return
        total = 0.0
        for lot in queue:
            part = per_unit * ((13 - lot["date"].month) / 12 if lot["date"].year == year else 1.0)
            lot["vap"] += part
            total += lot["qty"] * part
        if total > 0:
            income.append({"Platform": platform, "Asset_ID": asset, "Kind": "vap", "Gross_EUR": total,
                           "Date": pd.Timestamp(year + 1, 1, 2) + pd.offsets.BDay(0), "Taxable_EUR": share * total})

    year = group["date"].iloc[0].year
    for row in group.itertuples(index=False):
        while year < row.date.year:
            year_end(year)
            year += 1
        if row.type == "buy" and row.quantity > 0:
            queue.append({"qty": row.quantity, "price": row.price, "date": row.date, "vap": 0.0,
                          "cost": row.price + row.broker_fee / row.quantity})
        elif row.type == "sell":
            left, taken = row.quantity, []
            while left > 0 and queue:                       # the engine's FIFO, step for step
                oldest = queue[0]
                if oldest["qty"] < left or np.isclose(oldest["qty"], left, atol=QTY_TOLERANCE):
                    taken.append((oldest, oldest["qty"]))
                    left -= oldest["qty"]
                    queue.pop(0)
                else:
                    taken.append((oldest, left))
                    oldest["qty"] -= left
                    left = 0
            sold = sum(n for _, n in taken)
            fee_per_unit = row.broker_fee / sold if sold > 0 else 0.0
            for lot, n in taken:
                gain = n * (row.price - fee_per_unit - lot["cost"] - lot["vap"])
                tax_free = regime == "private" and row.date > lot["date"] + pd.DateOffset(years=years_held)
                sales.append({"Platform": platform, "Asset_ID": asset, "Category": category, "Bought": lot["date"],
                              "Date": row.date, "Units": n, "Proceeds_EUR": n * (row.price - fee_per_unit),
                              "Cost_EUR": n * lot["cost"], "VAP_EUR": n * lot["vap"], "Gain_EUR": gain,
                              "Pot": "tax-free" if tax_free else pot, "Taxable_EUR": 0.0 if tax_free else share * gain})
        elif row.type == "rights_sale":                    # sold subscription rights: the proceeds are a gain
            gain = row.quantity * row.price - row.broker_fee
            sales.append({"Platform": platform, "Asset_ID": asset, "Category": category, "Bought": row.date,
                          "Date": row.date, "Units": row.quantity, "Proceeds_EUR": gain, "Cost_EUR": 0.0,
                          "VAP_EUR": 0.0, "Gain_EUR": gain, "Pot": "other", "Taxable_EUR": gain})
        elif row.type in ("dividend", "interest") and regime == "capital":
            net = row.dividend_after_taxes if row.type == "dividend" else row.interest_after_taxes
            gross = net + row.tax_withheld
            if gross != 0:
                income.append({"Platform": platform, "Asset_ID": asset, "Kind": row.type, "Gross_EUR": gross,
                               "Date": row.date, "Taxable_EUR": gross * (share if fund else 1.0)})
                if row.type == "dividend":
                    paid[row.date.year] = paid.get(row.date.year, 0.0) + gross
    while year < this_year:
        year_end(year)
        year += 1
    held = sum(lot["qty"] for lot in queue) > QTY_TOLERANCE      # as the engine: a position only above this
    lots = [{"Platform": platform, "Asset_ID": asset, "Category": category, "Units": lot["qty"],
             "Buy_Price_EUR": lot["price"], "Unit_Cost_EUR": lot["cost"], "VAP_per_Unit_EUR": lot["vap"],
             "Bought": lot["date"]} for lot in queue if held and lot["qty"] > _EPS]
    return lots, sales, income, [(asset, y) for y in missing]


def replay(records, categories, paths, today):
    """Every record group (asset per platform), in the engine's order and FIFO. Returns the open
    lots, the sales (lot by lot), the income (dividends, interest, Vorabpauschale) and the (asset,
    year) pairs whose Vorabpauschale could not be computed for lack of prices."""
    out = [[], [], [], []]
    for _, group in records.groupby("group_id", sort=False):
        asset = group["asset_id"].iloc[0]
        category = categories.at[asset, "Category"] if asset in categories.index else "stock"
        for part, rows in zip(out, _replay_group(group, category, paths.get(asset), today.year), strict=True):
            part += rows
    lots, sales, income, missing = out
    return (pd.DataFrame(lots, columns=["Platform", "Asset_ID", "Category", "Units", "Buy_Price_EUR", "Unit_Cost_EUR",
                                        "VAP_per_Unit_EUR", "Bought"]),
            pd.DataFrame(sales, columns=["Platform", "Asset_ID", "Category", "Bought", "Date", "Units", "Proceeds_EUR",
                                         "Cost_EUR", "VAP_EUR", "Gain_EUR", "Pot", "Taxable_EUR"]),
            pd.DataFrame(income, columns=["Platform", "Asset_ID", "Date", "Kind", "Gross_EUR", "Taxable_EUR"]),
            sorted(missing))


def check_replay(lots, raw_active):
    """The replay's open lots against the engine's: same units, purchase prices and dates per asset
    and platform, in the same order."""
    mine = {k: g for k, g in lots.groupby(["Asset_ID", "Platform"])}
    engine = {(a["Asset_ID"], a["Broker"]): a["Lots"] for a in raw_active}
    engine = {k: [lot for lot in v if lot["qty"] > _EPS] for k, v in engine.items()}
    engine = {k: v for k, v in engine.items() if v}
    assert set(mine) == set(engine), f"open lots differ from the engine's for {sorted(set(mine) ^ set(engine))}"
    for key, theirs in engine.items():
        ours = mine[key]
        assert len(ours) == len(theirs) and np.allclose(ours["Units"], [lot["qty"] for lot in theirs]) \
            and np.allclose(ours["Buy_Price_EUR"], [lot["price"] for lot in theirs]) \
            and (ours["Bought"].to_numpy() == np.array([lot["date"] for lot in theirs], dtype="datetime64[ns]")).all(), \
            f"open lots of {key} differ from the engine's"


# ---- overrides ----------------------------------------------------------------------------------
def write_overrides_template(path, platforms):
    """Writes the optional overrides file (one row per platform and one for other banks, all values
    empty) if it does not exist yet. Returns True if it was written."""
    if path.exists():
        return False
    rows = list(platforms) + [OTHER_BANKS]
    pd.DataFrame({"Platform": rows, **{c: np.nan for c in OVERRIDE_NUMBERS[:2]}, "Loss_Certificate_Years": "",
                  **{c: np.nan for c in OVERRIDE_NUMBERS[2:]},
                  "Note": [OVERRIDE_NOTE] * len(platforms) + [OTHER_BANKS_NOTE]}).to_csv(path, index=False)
    return True


def load_overrides(path, platforms):
    """The overrides file, checked: known platforms (plus other banks), numbers where given,
    pots, fee, spread and income not negative, years as numbers. Empty cells, and columns a file
    from an earlier version lacks, stay NaN."""
    table = pd.read_csv(path, dtype={"Loss_Certificate_Years": str})
    table = table.reindex(columns=["Platform", *OVERRIDE_NUMBERS, "Loss_Certificate_Years"])
    assert table["Platform"].is_unique, f"{path.name} has more than one row for a platform"
    unknown = sorted(set(table["Platform"]) - set(platforms) - {OTHER_BANKS})
    assert not unknown, f"{path.name} names platforms without records: {unknown}"
    table = table.set_index("Platform").reindex(list(platforms) + [OTHER_BANKS])
    numbers = table[OVERRIDE_NUMBERS].apply(pd.to_numeric, errors="coerce")
    bad = [c for c in OVERRIDE_NUMBERS if (numbers[c].isna() & table[c].notna()).any()]
    assert not bad, f"non-numeric values in {path.name}, columns {bad}"
    assert (numbers.fillna(0) >= 0).all().all(), f"pots, fee, spread and income in {path.name} must not be negative"
    assert numbers["Spread"].fillna(0).le(0.2).all(), f"Spread in {path.name} is a share, e.g. 0.01 for 1%"
    years = table["Loss_Certificate_Years"].fillna("").astype(str).str.replace(" ", "")
    assert years.str.fullmatch(r"(\d{4}(;\d{4})*)?").all(), f"Loss_Certificate_Years in {path.name}: e.g. 2023;2024"
    numbers["Loss_Certificate_Years"] = years.map(lambda s: {int(y) for y in s.split(";") if y})
    return numbers


# ---- loss pots and this year's tax state --------------------------------------------------------
def platform_years(sales, income, platforms, this_year, certificates):
    """Per platform and year, from its first taxable event to this year: the taxable stock and
    other amounts, the pots carried in, the capital income after offsetting and the pots carried
    out. certificates: {platform: years} in which a loss certificate emptied the pots at year end."""
    capital = pd.concat([sales.loc[sales["Pot"].isin(["stock", "other"]), ["Platform", "Date", "Pot", "Taxable_EUR"]],
                         income.assign(Pot="other")[["Platform", "Date", "Pot", "Taxable_EUR"]]])
    capital = capital.assign(Year=capital["Date"].dt.year)
    sums = capital.groupby(["Platform", "Year", "Pot"])["Taxable_EUR"].sum()
    rows = []
    for platform in platforms:
        mine = capital.loc[capital["Platform"] == platform, "Year"]
        stock_pot = other_pot = 0.0
        for year in range(int(mine.min()) if len(mine) else this_year, this_year + 1):
            stock = float(sums.get((platform, year, "stock"), 0.0))
            other = float(sums.get((platform, year, "other"), 0.0))
            income_after, stock_net, other_net = offset_losses(stock - stock_pot, other - other_pot)
            rows.append({"Platform": platform, "Year": year, "Stock_EUR": stock, "Other_EUR": other,
                         "Stock_Pot_In_EUR": stock_pot, "Other_Pot_In_EUR": other_pot,
                         "Capital_Income_EUR": income_after, "Stock_Net_EUR": stock_net, "Other_Net_EUR": other_net})
            stock_pot, other_pot = max(0.0, -stock_net), max(0.0, -other_net)
            if year in certificates.get(platform, set()):
                stock_pot = other_pot = 0.0
    table = pd.DataFrame(rows)
    table["Stock_Pot_Out_EUR"] = (-table["Stock_Net_EUR"]).clip(lower=0.0) + 0.0
    table["Other_Pot_Out_EUR"] = (-table["Other_Net_EUR"]).clip(lower=0.0) + 0.0
    return table


def current_state(stock_net, other_net, stock_pot=np.nan, other_pot=np.nan):
    """This year's netting state of one platform (offset_losses' net amounts: income not offset
    when positive, a pot when negative), with the pots a broker shows replacing the rebuilt ones.
    A pot left means the income it could offset is gone: stock gains, if any pot is left; other
    income, if the other pot is."""
    stock = -min(stock_net, 0.0) if pd.isna(stock_pot) else float(stock_pot)
    other = -min(other_net, 0.0) if pd.isna(other_pot) else float(other_pot)
    stock_income = 0.0 if (stock > 0 or other > 0) else max(stock_net, 0.0)
    other_income = 0.0 if other > 0 else max(other_net, 0.0)
    return stock_income - stock, other_income - other


@dataclass
class TaxYear:
    platforms: pd.DataFrame     # per platform: pots in, amounts so far, income so far, pots now, net amounts
    capital_so_far: float       # your capital income this year so far, after loss offsetting
    private_so_far: float       # your taxable private gains this year so far
    allowance: float            # your yearly allowance
    year: int

    @property
    def allowance_left(self):
        return max(0.0, self.allowance - self.capital_so_far)


def tax_year(years, sales, overrides, allowance, this_year):
    """Where you stand this year before the switch: per platform the rebuilt pots, this year's
    amounts and income so far, and the net amounts after the overrides (current pots, income
    missing from the records); for you, the capital income so far (platforms and other banks),
    the private gains so far and the allowance."""
    now = years[years["Year"] == this_year].set_index("Platform")
    rows = []
    for platform, r in now.iterrows():
        o = overrides.loc[platform]
        missing_income = 0.0 if pd.isna(o["Capital_Income_EUR"]) else float(o["Capital_Income_EUR"])
        _, stock_net, other_net = offset_losses(r["Stock_Net_EUR"], r["Other_Net_EUR"] + missing_income)
        stock_net, other_net = current_state(stock_net, other_net, o["Stock_Loss_Pot_EUR"], o["Other_Loss_Pot_EUR"])
        rows.append({"Platform": platform, "Stock_Pot_Start_EUR": r["Stock_Pot_In_EUR"],
                     "Other_Pot_Start_EUR": r["Other_Pot_In_EUR"], "Stock_So_Far_EUR": r["Stock_EUR"],
                     "Other_So_Far_EUR": r["Other_EUR"] + missing_income,
                     "Capital_Income_So_Far_EUR": max(stock_net, 0.0) + max(other_net, 0.0),
                     "Stock_Pot_Now_EUR": max(0.0, -stock_net), "Other_Pot_Now_EUR": max(0.0, -other_net),
                     "Pots_From": "broker" if o[["Stock_Loss_Pot_EUR", "Other_Loss_Pot_EUR"]].notna().any() else "records",
                     "Stock_Net_EUR": stock_net, "Other_Net_EUR": other_net})
    table = pd.DataFrame(rows).set_index("Platform")
    other_banks = overrides.at[OTHER_BANKS, "Capital_Income_EUR"]
    capital = float(table["Capital_Income_So_Far_EUR"].sum()) + (0.0 if pd.isna(other_banks) else float(other_banks))
    this = sales[(sales["Date"].dt.year == this_year) & (sales["Pot"] == "private")]
    return TaxYear(table, capital, float(this["Taxable_EUR"].sum()), allowance, this_year)
