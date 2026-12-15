"""German tax model for the walk-forward backtest (notebook 10).

The simulated portfolio sits in ONE German securities account and is taxed the way a German
bank taxes a private investor (rules as of 2026):

Capital income (Abgeltungsteuer) - stocks, funds / ETFs, bonds, commodity ETCs
    * flat rate: 25% plus 5.5% solidarity surcharge on it = 26.375% (no church tax),
      withheld by the bank at each sale
    * two loss pots: stock losses offset only stock gains; other losses offset any gain
    * annual allowance (Sparer-Pauschbetrag), applied after loss offsetting; unused allowance
      expires at year end, unused losses carry forward
    * within a calendar year a later loss refunds tax already withheld
    * partial exemption (Teilfreistellung) on fund income, for gains and losses alike:
      equity funds 30%, mixed funds 15%
Private disposals (Section 23 EStG) - crypto, physical gold / gold ETCs with a delivery right,
directly owned property
    * tax-free once held longer than the holding period (1 year; property 10 years)
    * otherwise taxed at the personal income tax rate, but only if the year's net gain reaches
      the exemption threshold (Freigrenze: below it nothing is taxed, at or above it everything)
    * losses offset private-disposal gains only and carry forward
    * charged at the sale like withholding; in reality it is assessed with the tax return

Units are sold first-in, first-out (FIFO). German law applies FIFO per securities account and
per crypto wallet; the simulation has exactly one of each, so FIFO runs per asset.

Simplifications: trading costs are not deducted from taxable gains (slightly conservative);
dividends, interest coupons and the annual Vorabpauschale are not modelled.
"""
from dataclasses import dataclass

import numpy as np
import pandas as pd

# category -> (regime, loss pot, taxable share of gains and losses)
TAX_CATEGORIES = {
    "stock":              ("capital", "stock",   1.00),
    "equity_etf":         ("capital", "other",   0.70),   # 30% partial exemption
    "mixed_fund":         ("capital", "other",   0.85),   # 15% partial exemption
    "other_fund":         ("capital", "other",   1.00),   # e.g. money market funds
    "bond":               ("capital", "other",   1.00),
    "commodity_etc":      ("capital", "other",   1.00),   # no delivery right / futures based
    "crypto":             ("private", "private", 1.00),
    "gold_physical":      ("private", "private", 1.00),   # incl. gold ETCs with a delivery right
    "real_estate_direct": ("private", "private", 1.00),
}
HOLDING_YEARS = {"crypto": 1, "gold_physical": 1, "real_estate_direct": 10}
POTS = ("stock", "other", "private")
_EPS = 1e-9                                              # units below this count as zero

SETTINGS_TEMPLATE = pd.DataFrame(
    [("capital_gains_rate", 0.26375, "Abgeltungsteuer 25% plus solidarity surcharge (5.5% of it); no church tax"),
     ("allowance_eur", 2000, "Sparer-Pauschbetrag per calendar year (couple: 2000, single: 1000)"),
     ("private_sales_threshold_eur", 1000, "Freigrenze for private disposals (crypto, gold) per calendar year"),
     ("personal_income_tax_rate", np.nan, "FILL IN: your marginal income tax rate as a decimal, e.g. 0.42")],
    columns=["Setting", "Value", "Description"])


@dataclass(frozen=True)
class TaxSettings:
    capital_gains_rate: float     # flat rate on capital income
    allowance: float              # EUR per calendar year
    private_threshold: float      # EUR per calendar year (Freigrenze)
    personal_rate: float          # marginal income tax rate for private disposals


def write_tax_templates(settings_path, classes_path, classes, mapper, positions):
    """Writes whichever of the two tax files does not exist yet, as a template to fill in.
    Returns the paths written (empty if both files already existed)."""
    written = []
    if not settings_path.exists():
        SETTINGS_TEMPLATE.to_csv(settings_path, index=False)
        written.append(settings_path)
    if not classes_path.exists():
        classification_template(classes, mapper, positions).to_csv(classes_path, index=False)
        written.append(classes_path)
    return written


def load_tax_settings(path):
    """Reads tax_settings.csv (Setting, Value, Description) and checks that the personal income
    tax rate has been filled in."""
    values = pd.read_csv(path).set_index("Setting")["Value"]
    rate = pd.to_numeric(values.get("personal_income_tax_rate"), errors="coerce")
    assert pd.notna(rate) and 0 < rate < 1, \
        f"fill in personal_income_tax_rate (a decimal such as 0.42) in {path}, then rerun"
    return TaxSettings(capital_gains_rate=float(values["capital_gains_rate"]),
                       allowance=float(values["allowance_eur"]),
                       private_threshold=float(values["private_sales_threshold_eur"]),
                       personal_rate=float(rate))


def classification_template(classes, mapper, positions):
    """One row per pipeline ticker. The tax category is filled in where the data decides it
    (asset class, Sector = Cryptocurrency, Industry = MoneyMarketFunds); ETFs and commodities
    are left empty with a note, because only the investor knows the product type."""
    ticker_col = "yfinance_tickters" if "yfinance_tickters" in mapper.columns else "yfinance_tickers"
    m = mapper.rename(columns={ticker_col: "Ticker"}).drop_duplicates("Ticker").set_index("Ticker")
    pos = positions.drop_duplicates("ISIN").set_index("ISIN")
    lookup = lambda frame, col, key: str(frame[col].get(key, "")) if col in frame.columns else ""

    rows = []
    for ticker, asset_class in classes.items():
        isin = lookup(m, "ISIN", ticker)
        sector = lookup(pos, "Sector", isin).strip().lower()
        industry = lookup(pos, "Industry", isin).strip().lower()
        if asset_class == "Crypto" or sector == "cryptocurrency":
            category, note = "crypto", "auto: crypto"
        elif asset_class == "Stocks":
            category, note = "stock", "auto: stock"
        elif asset_class == "Bond":
            category, note = (("other_fund", "auto: money market fund") if industry == "moneymarketfunds"
                              else ("bond", "auto: bond"))
        elif asset_class == "RealEstate":
            category, note = "real_estate_direct", "auto: directly owned property"
        elif asset_class == "ETF":
            category, note = "", "FILL IN: equity_etf / mixed_fund / other_fund"
        elif asset_class == "Commodity":
            category, note = "", "FILL IN: gold_physical (physical gold or ETC with delivery right) / commodity_etc"
        else:
            category, note = "", f"FILL IN: one of {', '.join(TAX_CATEGORIES)}"
        rows.append({"Ticker": ticker, "ISIN": isin, "Security_Name": lookup(m, "Security Name", ticker),
                     "Asset_Class": asset_class, "Tax_Category": category, "Note": note})
    return pd.DataFrame(rows)


def load_tax_classification(path, classes):
    """Tax category per ticker from tax_classification.csv; checks that every pipeline ticker
    has exactly one valid category."""
    table = pd.read_csv(path, dtype=str).fillna("")
    category = table.drop_duplicates("Ticker").set_index("Ticker")["Tax_Category"].str.strip()
    missing = sorted(set(classes.index) - set(category.index))
    assert not missing, f"{path.name} has no row for {missing}: add them, or delete the file to regenerate it"
    category = category.loc[classes.index]
    empty = category.index[category == ""].tolist()
    assert not empty, f"fill in Tax_Category in {path} for: {empty}"
    invalid = sorted(set(category) - set(TAX_CATEGORIES))
    assert not invalid, f"unknown Tax_Category {invalid}; allowed: {list(TAX_CATEGORIES)}"
    return category


def offset_losses(stock, other):
    """Loss offsetting of one year's capital income. stock, other: net taxable amounts of the
    two pots (gains minus losses, carried losses included). Returns the capital income the
    allowance applies to, and the stock and other amounts left after the offsetting."""
    if other < 0 < stock:                               # other losses also offset stock gains
        used = min(-other, stock)
        stock, other = stock - used, other + used
    return max(stock, 0.0) + max(other, 0.0), stock, other   # stock losses never offset other gains


def harvest_room(stock, other, allowance):
    """Extra gain each pot can still realize this year without tax, given the pots' net
    amounts as in offset_losses: (stock room, other room). A stock gain first fills any stock
    loss, then counts against the allowance; an other gain counts against the allowance after
    other losses, and stock losses never absorb it. Both are 0 once the allowance is used."""
    capital, _, _ = offset_losses(stock, other)
    if capital >= allowance:
        return 0.0, 0.0
    return allowance - stock - other, allowance - max(stock, 0.0) - other


def liability(ytd, carry, settings):
    """Tax for one calendar year from its realized taxable amounts per pot (ytd) and the
    losses carried in from earlier years (carry, positive numbers). Returns the tax and the
    losses left over to carry into the next year."""
    capital, stock, other = offset_losses(ytd["stock"] - carry["stock"], ytd["other"] - carry["other"])
    tax = settings.capital_gains_rate * max(capital - settings.allowance, 0.0)

    private = ytd["private"] - carry["private"]
    if private >= settings.private_threshold:            # Freigrenze: all or nothing
        tax += settings.personal_rate * private
    left = {"stock": max(-stock, 0.0), "other": max(-other, 0.0), "private": max(-private, 0.0)}
    return tax, left


class TaxAccount:
    """Lots, loss pots and tax payments of one simulated account.

    categories : tax category per ticker, in the portfolio's ticker order
    keep       : tickers that are never sold (RealEstate); excluded from liquidation estimates
    """

    def __init__(self, categories, settings, keep=()):
        self.settings = settings
        self.category = categories
        self.tickers = list(categories.index)
        self.lots = {t: [] for t in self.tickers}        # lot = [buy date, units, unit cost, taxable until]
        self.year = None
        self.ytd = dict.fromkeys(POTS, 0.0)
        self.carry = dict.fromkeys(POTS, 0.0)
        self.paid_ytd = 0.0
        self._meta = {t: (POTS.index(TAX_CATEGORIES[c][1]), TAX_CATEGORIES[c][2],
                          TAX_CATEGORIES[c][0] == "capital", t not in set(keep))
                      for t, c in categories.items()}
        self._arrays = None                              # cached array view of all lots

    # ---- calendar year -------------------------------------------------------------------
    def _state_at(self, date):
        """(ytd, carry, paid) as they stand on `date`: a new year starts with the old year's
        unused losses carried forward and nothing realized or paid yet."""
        if self.year is None or date.year == self.year:
            return self.ytd, self.carry, self.paid_ytd
        _, carry = liability(self.ytd, self.carry, self.settings)
        return dict.fromkeys(POTS, 0.0), carry, 0.0

    def _enter_year(self, date):
        self.ytd, self.carry, self.paid_ytd = self._state_at(date)
        self.year = date.year

    # ---- trading -------------------------------------------------------------------------
    def buy(self, ticker, date, units, price):
        """Adds a lot. Private-disposal lots record the date after which a sale is tax-free."""
        years = HOLDING_YEARS.get(self.category[ticker])
        taxable_until = date + pd.DateOffset(years=years) if years else pd.Timestamp.max
        self.lots[ticker].append([date, units, price, taxable_until])
        self._arrays = None

    def _realize(self, ticker, date, units, price, apply):
        """Taxable amount of selling `units` FIFO at `price`, and its loss pot. Consumes the
        lots only when apply=True, so the same code previews a trade's tax."""
        regime, pot, share = TAX_CATEGORIES[self.category[ticker]]
        lots, gain, left = self.lots[ticker], 0.0, units
        for lot in lots:
            if left <= _EPS:
                break
            take = min(lot[1], left)
            if regime == "capital" or date <= lot[3]:    # private lots: tax-free after the holding period
                gain += take * (price - lot[2])
            left -= take
        assert left <= _EPS * max(1.0, units), f"selling more {ticker} than held"
        if apply:
            left = units
            while left > _EPS and lots:
                take = min(lots[0][1], left)
                lots[0][1] -= take
                left -= take
                if lots[0][1] <= _EPS:
                    lots.pop(0)
            self._arrays = None
        return pot, share * gain

    def sell(self, ticker, date, units, price):
        """Sells FIFO and books the taxable amount in this year's pot."""
        self._enter_year(date)
        pot, amount = self._realize(ticker, date, units, price, apply=True)
        self.ytd[pot] += amount

    def tax_due_after(self, date, sales):
        """Tax that would be due now (negative = refund) if `sales` [(ticker, units, price)]
        were made on `date`. Nothing is changed."""
        ytd, carry, paid = self._state_at(date)
        ytd = dict(ytd)
        for ticker, units, price in sales:
            pot, amount = self._realize(ticker, date, units, price, apply=False)
            ytd[pot] += amount
        return liability(ytd, carry, self.settings)[0] - paid

    def settle(self, date):
        """Charges (or refunds) the difference between this year's tax and what was paid."""
        self._enter_year(date)
        tax, _ = liability(self.ytd, self.carry, self.settings)
        due, self.paid_ytd = tax - self.paid_ytd, tax
        return due

    # ---- year-end gain harvest -----------------------------------------------------------
    def harvest_plan(self, date, prices):
        """Gains to realize on `date` so that this year's capital income, after loss offsetting,
        rises to the allowance and no further: the units are sold and bought back at once, so
        the gain becomes tax-free and the cost basis rises. Only gains are realized: each asset's
        lots are sold oldest first (FIFO, as the law requires) and the asset stops at its first
        lot without a gain. Capital-income assets only, and none in `keep`: crypto and physical
        gold are tax-free after the holding period, and a sale would restart it. Assets whose
        oldest lot has the highest taxable gain per euro go first, so the fewest euros trade.
        prices: array in ticker order. Returns [(ticker, units, taxable gain)]."""
        ytd, carry, _ = self._state_at(date)
        stock, other = ytd["stock"] - carry["stock"], ytd["other"] - carry["other"]
        candidates = []
        for i, t in enumerate(self.tickers):
            _, share, capital, sold = self._meta[t]
            lots = self.lots[t]
            if capital and sold and lots and prices[i] > lots[0][2]:
                candidates.append((share * (prices[i] - lots[0][2]) / prices[i], i, t))

        plan = []
        for _, i, t in sorted(candidates, reverse=True):
            pot, share = POTS[self._meta[t][0]], self._meta[t][1]
            units = taxable = 0.0
            for lot in self.lots[t]:
                room = harvest_room(stock, other, self.settings.allowance)[0 if pot == "stock" else 1]
                gain = share * (prices[i] - lot[2])          # taxable gain per unit
                if gain <= 0 or room <= _EPS:
                    break
                take = min(lot[1], room / gain)
                units, taxable = units + take, taxable + take * gain
                if pot == "stock":
                    stock += take * gain
                else:
                    other += take * gain
                if take < lot[1]:                            # the room is used up
                    break
            if units > _EPS:
                plan.append((t, units, taxable))
            if max(harvest_room(stock, other, self.settings.allowance)) <= _EPS:
                break
        return plan

    # ---- liquidation estimate ------------------------------------------------------------
    def _lot_arrays(self):
        if self._arrays is None:
            rows = [(self.tickers.index(t), lot[1], lot[2], lot[3].value) + self._meta[t]
                    for t in self.tickers for lot in self.lots[t]]
            cols = list(zip(*rows)) if rows else [()] * 8
            self._arrays = [np.asarray(c, dtype=d) for c, d in
                            zip(cols, [int, float, float, np.int64, int, float, bool, bool])]
        return self._arrays

    def liquidation_tax(self, date, prices):
        """Tax due now (negative = refund) if every lot except `keep` were sold on `date`
        at `prices` (array in ticker order)."""
        ytd, carry, paid = self._state_at(date)
        idx, units, cost, until, pot, share, capital, sold = self._lot_arrays()
        if len(idx):
            gains = units * (prices[idx] - cost) * share
            taxable = sold & (capital | (date.value <= until))
            per_pot = np.bincount(pot, weights=np.where(taxable, gains, 0.0), minlength=len(POTS))
            ytd = {p: ytd[p] + per_pot[i] for i, p in enumerate(POTS)}
        return liability(ytd, carry, self.settings)[0] - paid
