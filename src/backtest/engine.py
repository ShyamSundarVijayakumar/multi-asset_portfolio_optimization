"""Portfolio simulation with trading costs and German taxes (notebook 10).

A Portfolio holds units of each asset (bought at a price index that starts near 1), cash and a
TaxAccount. A trade moves the portfolio to target weights and pays, in EUR:
    fixed fee     fee_per_trade for every asset whose position changes (by at least 1 cent)
    spread cost   spread_cost x traded value
    tax           withheld on the sales (negative = refund of tax paid earlier in the year)
The amount invested is the portfolio's value minus these costs, so a trade's costs are found by
a short fixed-point iteration (more costs -> smaller positions -> slightly different sales).

RealEstate (`fixed`) is bought once and never traded again: later trades rebalance only the
other assets, around whatever weight RealEstate has drifted to.

With harvest_gains, every portfolio also harvests gains on the last trading day of each year:
it sells and at once buys back just enough units with gains to use that year's unused allowance
(TaxAccount.harvest_plan), so the gain is realized tax-free and the cost basis rises. Losses are
never realized for this.

Every day the portfolio is also valued as if everything except RealEstate were sold that day
after fees, spread and tax ("wealth"). This after-tax liquidation value is what all scenario
results are measured on, so taxes deferred by holding count as owed, not as free money.

Rules decide when to trade:
    PeriodicRule   trade at every scheduled date (monthly rebalancing, scenario B)
    BandRule       trade only when an asset class leaves its tolerance band (scenario B)
    HoldRule       buy at the start, never rebalance (buy and hold, scenario B)
    CrashBandRule  BandRule plus a daily crash check per asset (sensitivity run)

Runners:
    run_rule         one run of a rule over a calendar
    run_from_starts  one run per start date, each to the end of the calendar (scenario B)
    run_windows      buy once, value just over a year later, per start date (scenario A)
"""
import numpy as np
import pandas as pd

from src.backtest.taxes import TaxAccount

MIN_TRADE_EUR = 0.01            # smaller position changes are not traded


def year_ends(dates):
    """The last date of each calendar year in `dates` that is followed by a date of a later
    year. The final date never counts: nothing shows that it closes its year."""
    dates = pd.DatetimeIndex(dates)
    return set(dates[:-1][dates.year[:-1] != dates.year[1:]])


class Portfolio:
    def __init__(self, prices, categories, settings, fee_per_trade, spread_cost, fixed, start_cash,
                 harvest_gains=False):
        """prices: price index per asset (dates x tickers); categories: tax category per ticker;
        fixed: tickers bought once and never traded again; start_cash: EUR; harvest_gains: use
        each year's unused allowance with a gain harvest on the last trading day of the year."""
        self.dates = prices.index
        self.tickers = list(prices.columns)
        self._row = pd.Series(np.arange(len(prices)), index=prices.index)
        self._P = prices.to_numpy(dtype=float)
        self.fixed = np.isin(self.tickers, list(fixed))
        self.fee, self.spread = fee_per_trade, spread_cost
        self.start_value = float(start_cash)
        self.cash = float(start_cash)
        self.units = np.zeros(len(self.tickers))
        self.tax = TaxAccount(categories.loc[self.tickers], settings, keep=fixed)
        self.harvest_gains = harvest_gains
        self.log = []

    # ---- valuation -----------------------------------------------------------------------
    def prices_on(self, date):
        return self._P[self._row[date]]

    def holdings(self, date):
        """EUR value of each position."""
        return self.units * self.prices_on(date)

    def value(self, date):
        return float(self.holdings(date).sum() + self.cash)

    def is_empty(self):
        return not (self.units > 0).any()

    def class_weights(self, date, classes):
        """Share of the invested value in each asset class."""
        h = pd.Series(self.holdings(date), index=self.tickers)
        return h.groupby(classes.loc[self.tickers].to_numpy()).sum() / h.sum()

    def liquidation_value(self, date):
        """Value after selling everything except the fixed assets on `date`: minus fees,
        spread and the tax this sale would trigger (plus any refund it would trigger)."""
        h = self.holdings(date)
        sold = ~self.fixed & (self.units > 0)
        costs = self.fee * sold.sum() + self.spread * h[sold].sum()
        return self.value(date) - costs - self.tax.liquidation_tax(date, self.prices_on(date))

    # ---- trading -------------------------------------------------------------------------
    def rebalance(self, date, target, reason=""):
        """Trades to `target` weights (Series over tickers) and logs the trade. The first trade
        buys everything from cash; later trades leave the fixed assets untouched and spread the
        rest of the money over the other assets in proportion to their target weights."""
        prices = self.prices_on(date)
        current = self.units * prices
        value_before = float(current.sum() + self.cash)
        tradable = np.ones(len(self.tickers), bool) if self.is_empty() else ~self.fixed
        w = target.reindex(self.tickers).fillna(0.0).to_numpy(dtype=float)[tradable]
        w = w / w.sum()
        budget = current[tradable].sum() + self.cash
        names = np.array(self.tickers)[tradable]

        def plan(cost):
            """Trades if `cost` EUR is set aside for costs, and what those trades really cost."""
            delta = w * (budget - cost) - current[tradable]
            traded = np.abs(delta) >= MIN_TRADE_EUR
            sales = [(t, -d / p, p) for t, d, p, k in zip(names, delta, prices[tradable], traded) if k and d < 0]
            fees, spread = self.fee * traded.sum(), self.spread * np.abs(delta[traded]).sum()
            return delta, traded, fees, spread, fees + spread + self.tax.tax_due_after(date, sales)

        cost, seen = 0.0, []
        for _ in range(50):                              # fixed point: costs <-> position sizes
            delta, traded, fees, spread, new_cost = plan(cost)
            if abs(new_cost - cost) < 1e-7:
                break
            seen.append(new_cost)
            cost = new_cost
        else:
            # The costs jump between values instead of settling: a position whose change sits at
            # the 1-cent limit (its fee comes and goes) or the year's private gains at the
            # exemption threshold. Reserve the largest of these costs; the unspent rest stays cash.
            delta, traded, fees, spread, _ = plan(max(seen[-10:]))

        positions = np.flatnonzero(tradable)
        for k in np.flatnonzero(traded & (delta < 0)):   # sell first, then buy
            i, units = positions[k], -delta[k] / prices[positions[k]]
            self.tax.sell(self.tickers[i], date, min(units, self.units[i]), prices[i])
            self.units[i] = max(self.units[i] - units, 0.0)
        for k in np.flatnonzero(traded & (delta > 0)):
            i, units = positions[k], delta[k] / prices[positions[k]]
            self.tax.buy(self.tickers[i], date, units, prices[i])
            self.units[i] += units
        tax = self.tax.settle(date)

        self.cash += -delta[traded].sum() - fees - spread - tax   # ~0: sub-cent leftovers (or the unspent reserve)
        self.log.append({"Date": date, "Reason": reason, "Value_Before": value_before,
                         "Trades": int(traded.sum()), "Turnover": 0.5 * float(np.abs(delta[traded]).sum()) / budget,
                         "Traded_EUR": float(np.abs(delta[traded]).sum()), "Fees_EUR": float(fees),
                         "Spread_EUR": float(spread), "Tax_EUR": float(tax)})

    def harvest(self, date):
        """Year-end gain harvest: sells the units TaxAccount.harvest_plan picks and buys the same
        assets back at once at the same price. The sale pays a fee and the spread on both legs,
        so every position stays, minus these costs, at a higher cost basis. An asset takes part
        only if the tax its gain saves on a later sale is larger than these costs. Logged with
        the reason "harvest" and the taxable gain realized (Harvested_EUR)."""
        prices = self.prices_on(date)
        rate = self.tax.settings.capital_gains_rate
        legs = []
        for ticker, units, taxable in self.tax.harvest_plan(date, prices):
            i = self.tickers.index(ticker)
            sold = units * prices[i]
            bought = (sold * (1.0 - self.spread) - 2 * self.fee) / (1.0 + self.spread)   # what the costs leave
            if rate * taxable > sold - bought:
                legs.append((i, ticker, units, sold, bought, taxable))
        if not legs:
            return
        value_before = self.value(date)
        for i, ticker, units, _, bought, _ in legs:
            self.tax.sell(ticker, date, units, prices[i])
            self.tax.buy(ticker, date, bought / prices[i], prices[i])
            self.units[i] += bought / prices[i] - units
        tax = self.tax.settle(date)
        assert abs(tax) < 1e-6, f"the harvest on {date:%Y-%m-%d} would pay tax ({tax:.6f} EUR)"
        sold, bought = sum(leg[3] for leg in legs), sum(leg[4] for leg in legs)
        self.cash -= tax                                 # the sale pays the purchase and both legs' costs
        self.log.append({"Date": date, "Reason": "harvest", "Value_Before": value_before,
                         "Trades": 2 * len(legs), "Turnover": 0.5 * (sold + bought) / value_before,
                         "Traded_EUR": sold + bought, "Fees_EUR": 2 * self.fee * len(legs),
                         "Spread_EUR": self.spread * (sold + bought), "Tax_EUR": tax,
                         "Harvested_EUR": sum(leg[5] for leg in legs)})


# ---- rules: when to trade -----------------------------------------------------------------
class PeriodicRule:
    """Trades to the target at every scheduled date (the monthly reference run)."""

    def __init__(self, targets):
        self.targets, self.reason = targets, ""

    def decide(self, date, portfolio):
        if date in self.targets.index:
            self.reason = "initial" if portfolio.is_empty() else "scheduled"
            return self.targets.loc[date]
        return None

    def after_trade(self, date, portfolio):
        pass


class BandRule:
    """Scenario B. Checks the asset-class weights at every scheduled date and trades only when a
    class has drifted outside its band around the weights set at the last trade. A class's band
    is its own width in percentage points, but at most `cap` x that class's weight, so small
    allocations cannot double before anything happens. RealEstate has no band."""

    def __init__(self, targets, classes, bands, cap=0.5):
        self.targets, self.classes, self.bands, self.cap = targets, classes, bands, cap
        self.center, self.reason = None, ""

    def band_breach(self, date, portfolio):
        """Name of the first class outside its band on `date`, or None."""
        weights = portfolio.class_weights(date, self.classes)
        for cls, width in self.bands.items():
            center = float(self.center.get(cls, 0.0))
            if abs(float(weights.get(cls, 0.0)) - center) > min(width, self.cap * center):
                return cls
        return None

    def decide(self, date, portfolio):
        if date not in self.targets.index:
            return None
        if portfolio.is_empty():
            self.reason = "initial"
            return self.targets.loc[date]
        cls = self.band_breach(date, portfolio)
        if cls is not None:
            self.reason = f"band: {cls}"
            return self.targets.loc[date]
        return None

    def after_trade(self, date, portfolio):
        self.center = portfolio.class_weights(date, self.classes)


class HoldRule:
    """Buys the target on the first scheduled date and never rebalances (buy and hold)."""

    def __init__(self, targets):
        self.targets, self.reason = targets, "initial"

    def decide(self, date, portfolio):
        if portfolio.is_empty() and date in self.targets.index:
            return self.targets.loc[date]
        return None

    def after_trade(self, date, portfolio):
        pass


class CrashBandRule(BandRule):
    """BandRule plus a daily crash check. An asset in `crash_classes` triggers a full rebalance
    when its return since the later of `window` trading days ago and the last trade falls below
    -min(sigmas x its predicted 20-day volatility, max_drop). Volatile assets therefore need a
    larger drop than calm ones. Checks run until `last_check` (end of the predictions)."""

    def __init__(self, targets, classes, bands, cap, target_fn, prices, vol20, crash_classes,
                 sigmas=3.0, max_drop=0.5, window=20, last_check=None):
        super().__init__(targets, classes, bands, cap)
        self.target_fn = target_fn                       # date -> target weights (any date)
        self._P = prices.to_numpy(dtype=float)
        self._row = pd.Series(np.arange(len(prices)), index=prices.index)
        self._vol = vol20.reindex(index=prices.index, columns=prices.columns).to_numpy(dtype=float)
        self._watch = classes.reindex(prices.columns).isin(crash_classes).to_numpy()
        self.sigmas, self.max_drop, self.window = sigmas, max_drop, window
        self.last_check = prices.index[-1] if last_check is None else last_check
        self._last_trade = 0

    def decide(self, date, portfolio):
        target = super().decide(date, portfolio)
        if target is not None or portfolio.is_empty() or date > self.last_check:
            return target
        i = self._row[date]
        ref = max(i - self.window, self._last_trade)
        if ref >= i:
            return None
        drop = self._P[i] / self._P[ref] - 1.0
        threshold = -np.minimum(self.sigmas * self._vol[i], self.max_drop)
        hit = self._watch & (portfolio.units > 0) & (drop < threshold)
        if hit.any():
            self.reason = f"crash: {portfolio.tickers[int(np.flatnonzero(hit)[0])]}"
            return self.target_fn(date)
        return None

    def after_trade(self, date, portfolio):
        super().after_trade(date, portfolio)
        self._last_trade = self._row[date]


# ---- runners --------------------------------------------------------------------------------
def run_rule(portfolio, calendar, rule):
    """Steps through `calendar` day by day, trading whenever `rule` says so, and harvesting gains
    at each year end after that day's trade (if the portfolio does so; never on the last day,
    whose value is the result). Returns the daily value before and after a hypothetical
    liquidation (Value_EUR, Wealth_EUR) and the trade log."""
    harvest_days = year_ends(calendar) if portfolio.harvest_gains else set()
    rows = []
    for date in calendar:
        target = rule.decide(date, portfolio)
        if target is not None:
            portfolio.rebalance(date, target, rule.reason)
            rule.after_trade(date, portfolio)
        if date in harvest_days:
            portfolio.harvest(date)
        rows.append({"Date": date, "Value_EUR": portfolio.value(date),
                     "Wealth_EUR": portfolio.liquidation_value(date)})
    return pd.DataFrame(rows).set_index("Date"), pd.DataFrame(portfolio.log)


def run_from_starts(new_portfolio, calendar, new_rule, starts):
    """Scenario B. One run per start date, each from that date to the end of `calendar`, with a
    fresh portfolio and a fresh rule (rules keep state, e.g. the band centre). Every start date
    must be a scheduled date of the rule, so that the first purchase happens on it.
    Returns {start: (daily curve, trade log)} as from run_rule."""
    runs = {}
    for start in starts:
        curve, log = run_rule(new_portfolio(), calendar[calendar >= start], new_rule())
        assert len(log) and log["Date"].iloc[0] == start, f"no purchase on the start date {start:%Y-%m-%d}"
        runs[start] = (curve, log)
    return runs


def run_windows(new_portfolio, targets, starts, hold_years=1):
    """Scenario A. For each start date: a fresh portfolio buys the target, holds it untouched
    (apart from the year-end gain harvest, if it does so) and is sold on the first trading day
    more than `hold_years` later (RealEstate is kept and counted at its value). Returns one row
    per window with the after-tax result; Costs_EUR are the fees and spread of every trade and
    of the final sale, Tax_EUR the tax paid along the way and on the final sale."""
    rows = []
    for start in starts:
        pf = new_portfolio()
        end = pf.dates[pf.dates > start + pd.DateOffset(years=hold_years)][0]
        pf.rebalance(start, targets.loc[start], "buy")
        if pf.harvest_gains:
            for day in sorted(d for d in year_ends(pf.dates) if start < d < end):
                pf.harvest(day)
        sale_tax = pf.tax.liquidation_tax(end, pf.prices_on(end))
        wealth = pf.liquidation_value(end)
        log = pd.DataFrame(pf.log)
        rows.append({"Start": start, "End": end, "Wealth_EUR": wealth,
                     "Return": wealth / pf.start_value - 1.0, "Tax_EUR": log["Tax_EUR"].sum() + sale_tax,
                     "Costs_EUR": (log["Fees_EUR"] + log["Spread_EUR"]).sum() + (pf.value(end) - wealth - sale_tax),
                     "Harvests": int((log["Reason"] == "harvest").sum())})
    return pd.DataFrame(rows)
