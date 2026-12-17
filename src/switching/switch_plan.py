"""Switching plan (notebook 11): the orders that move today's holdings to the final allocation of
notebook 10, and what they cost in fees, spread and German tax, from the lots and the tax year
that src/switching/tax_history.py rebuilds from your platform input files.

Tax of the switch, for the calendar year it falls in:
    capital income   each platform offsets the switch's gains with its own loss pots, as a bank
                     does; your allowance applies to the total of all platforms (exemption orders
                     can be moved between platforms during the year, and allowance left unused on
                     one is credited with the tax return); the flat rate applies to the rest.
                     The tax shown is the increase the switch causes in your year's tax.
    private sales    crypto and physical gold: tax-free after the holding period; within it, taxed
                     with the income tax return at the personal rate - all of the year's private
                     gains, and only if they reach the threshold
A sale's gain is its proceeds after fee and spread, minus the cost including the purchase fee and,
for funds, the Vorabpauschalen already taxed. Fee per order and spread are per platform.

Not traded: RealEstate, bonds (entered by hand, or listed ones the mapper puts in the class Bond)
and positions the pipeline does not model. The class Bond is the cash series: its target is held
as cash plus the bonds kept, and the cash pays for the purchases, the costs and the tax.
Prices are those of the positions file.
"""
import warnings
from dataclasses import dataclass

import numpy as np
import pandas as pd

from src.backtest.taxes import HOLDING_YEARS, TAX_CATEGORIES, offset_losses
from src.optimization.positions import is_real_estate, position_tickers

KEY = ["ISIN", "Security Name"]       # identifies a position in the positions file, and its lots
ANY = "any"                           # platform of a purchase of an asset not held yet: your choice
NOT_MODELLED = "Not modelled"
QTY_TOL = 1e-4                        # the positions file truncates quantities to 4 decimals
_UNITS_EPS = 1e-9                     # units below this count as zero
_CENT = 0.005
SALE_COLUMNS = ["Ticker", "Platform"] + KEY + ["Category", "Bought", "Units", "Gross_EUR", "Fee_EUR", "Spread_EUR",
                                               "Proceeds_EUR", "Cost_EUR", "VAP_EUR", "Gain_EUR", "Pot", "Taxable_EUR"]


# ---- inputs ---------------------------------------------------------------------------------
def is_cash(positions):
    """Uninvested broker cash: the engine names these positions cash_<platform>."""
    return positions["ISIN"].astype(str).str.strip().str.lower().str.startswith("cash_")


def check_lots(positions, lots):
    """Units of every position against its lots. A difference beyond the 4-decimal truncation of the
    positions file, or a position or lot without the other, means the input files changed after
    notebook 02 wrote the positions file."""
    held = positions[~is_cash(positions)]
    twice = held[held.duplicated(KEY, keep=False)]
    assert twice.empty, f"positions with the same ISIN and name: {twice['Security Name'].tolist()}"
    table = (held.set_index(KEY)["Current Quantity"].rename("Positions").to_frame()
             .join(lots.groupby(KEY)["Units"].sum().rename("Lots"), how="outer").fillna(0.0))
    off = table[(table["Lots"] - table["Positions"]).abs() > QTY_TOL + 1e-9]
    assert off.empty, (f"units differ between the positions file and the lots for "
                       f"{off.index.get_level_values('Security Name').tolist()} - rerun notebook 02, then this one")


def classify_positions(positions, mapper, classes):
    """Role of every position in the switch:
        traded  linked to a pipeline ticker outside RealEstate and Bond: sold or bought to its target
        cash    uninvested broker cash: pays for the purchases, the costs and the tax
        kept    RealEstate, bonds (bonds_... or listed ones in the class Bond) and positions the
                pipeline does not model: left as they are
    Adds Ticker (where modelled), Asset_Class ('Not modelled' where not) and Role."""
    ticker = position_tickers(positions, mapper)
    modelled = ticker.isin(classes.index)
    asset_class = ticker.map(classes).where(modelled)
    cash = is_cash(positions)
    real_estate = is_real_estate(positions) | asset_class.eq("RealEstate")
    bonds = ~cash & (positions["ISIN"].astype(str).str.lower().str.contains("bonds") | asset_class.eq("Bond"))
    out = positions.assign(Ticker=ticker.where(modelled), Asset_Class=asset_class.fillna(NOT_MODELLED),
                           Role=np.select([cash, real_estate | bonds | ~modelled], ["cash", "kept"], "traded"))
    out.loc[real_estate, "Asset_Class"] = "RealEstate"
    out.loc[cash | bonds, "Asset_Class"] = "Bond"
    return out


def ticker_names(mapper):
    """ISIN and Security Name of every ticker in the mapper (its first row), to name purchases of
    assets not held yet."""
    col = "yfinance_tickters" if "yfinance_tickters" in mapper.columns else "yfinance_tickers"
    return mapper.dropna(subset=[col]).drop_duplicates(col).set_index(col)[KEY]


def trading_costs(platforms, overrides, fee, spread):
    """Fee per single order and spread (a share of the order value) per platform: the overrides
    where given, else fee and spread; plus a row for purchases on a platform you choose (ANY).
    Savings-plan executions, often free, are not part of a switch, so their fees are no guide."""
    given = overrides.reindex(platforms)
    costs = pd.DataFrame({"Fee_per_Order_EUR": given["Fee_per_Order_EUR"].fillna(fee),
                          "Fee_From": np.where(given["Fee_per_Order_EUR"].notna(), "overrides", "default"),
                          "Spread": given["Spread"].fillna(spread),
                          "Spread_From": np.where(given["Spread"].notna(), "overrides", "default")},
                         index=pd.Index(platforms, name="Platform"))
    costs.loc[ANY] = [fee, "default", spread, "default"]
    return costs.astype({"Fee_per_Order_EUR": float, "Spread": float})


# ---- the plan -------------------------------------------------------------------------------
@dataclass
class SwitchPlan:
    targets: pd.DataFrame     # per ticker: value now, target and trade (EUR)
    orders: pd.DataFrame      # the trade list: one order per asset and platform, with fee and spread
    sales: pd.DataFrame       # per lot sold: proceeds after costs, cost, gain and the amount taxed
    taxes: pd.DataFrame       # per platform: taxable gains, income change, allowance to place, tax, pots after
    cash: pd.DataFrame        # per platform: cash before, flows of the switch, cash after
    classes: pd.DataFrame     # class weights now, in the final allocation and after the switch
    summary: pd.Series        # totals


def _sell(amount, holdings, lots, today):
    """Lots sold to raise `amount` EUR (at the positions' prices) of one ticker; holdings: its
    positions (KEY, Price_EUR). Within a platform the oldest lots go first (FIFO, as the law
    requires per account); across platforms, the one whose sale realizes the least taxable gain
    per euro goes first. Costs are added per order afterwards (_with_costs)."""
    def take(queue, price, units):
        rows = []
        for lot in queue:
            if units <= _UNITS_EPS:
                break
            regime, pot, share = TAX_CATEGORIES[lot["Category"]]
            n = min(lot["Units"], units)
            years = HOLDING_YEARS.get(lot["Category"])
            tax_free = regime == "private" and today > lot["Bought"] + pd.DateOffset(years=years)
            rows.append({"Platform": lot["Platform"], "ISIN": lot["ISIN"], "Security Name": lot["Security Name"],
                         "Category": lot["Category"], "Bought": lot["Bought"], "Units": n, "Gross_EUR": n * price,
                         "Cost_EUR": n * lot["Unit_Cost_EUR"], "VAP_EUR": n * lot["VAP_per_Unit_EUR"],
                         "Pot": "tax-free" if tax_free else pot, "Share": 0.0 if tax_free else share})
            units -= n
        return rows, units

    queues = []
    for h in holdings.to_dict("records"):
        mine = lots[(lots["ISIN"] == h["ISIN"]) & (lots["Security Name"] == h["Security Name"])]
        for _, queue in mine.groupby("Platform"):
            queues.append((queue.sort_values("Bought", kind="stable").to_dict("records"), h["Price_EUR"]))

    def taxable_per_euro(q):
        queue, price = q
        rows, _ = take(queue, price, min(amount / price, sum(lot["Units"] for lot in queue)))
        taxable = sum(r["Share"] * (r["Gross_EUR"] - r["Cost_EUR"] - r["VAP_EUR"]) for r in rows)
        return taxable / max(sum(r["Gross_EUR"] for r in rows), 1e-12)

    rows, left = [], amount
    for queue, price in sorted(queues, key=taxable_per_euro):
        if left <= _CENT:
            break
        sold, units_left = take(queue, price, left / price)
        rows += sold
        left = max(units_left, 0.0) * price
    assert left <= 0.01, f"cannot sell {amount:,.2f} EUR: the lots hold {amount - left:,.2f} EUR"
    return rows


def _with_costs(sales, costs):
    """Each sale order's fee and spread, shared over its lots by value; then proceeds, gain and
    taxable amount per lot."""
    order = sales.groupby(["Platform", "Ticker"] + KEY)["Gross_EUR"].transform("sum")
    platform = costs.loc[sales["Platform"]]
    weight = (sales["Gross_EUR"] / order.where(order > 0, 1.0)).to_numpy()
    fee = platform["Fee_per_Order_EUR"].to_numpy() * weight
    spread = platform["Spread"].to_numpy() * sales["Gross_EUR"].to_numpy()
    out = sales.assign(Fee_EUR=fee, Spread_EUR=spread)
    out["Proceeds_EUR"] = out["Gross_EUR"] - out["Fee_EUR"] - out["Spread_EUR"]
    out["Gain_EUR"] = out["Proceeds_EUR"] - out["Cost_EUR"] - out["VAP_EUR"]
    out["Taxable_EUR"] = out["Share"] * out["Gain_EUR"] + 0.0          # + 0.0: no -0.0 for tax-free lots
    return out[SALE_COLUMNS]


def switch_taxes(sales, state, settings):
    """Tax of the switch for the year it falls in (state: tax_history.TaxYear). Per platform: the
    switch's taxable stock and other gains, offset with the platform's pots and the income it has
    had this year, giving the change in its capital income and the pots after. For you: the tax
    on all platforms' income beyond your allowance, with and without the switch; the difference is
    the switch's tax. The allowance you have left is placed on the platforms with the largest
    income increase first (where to move your exemption orders before selling), and the tax is
    shown where it is withheld. Also the tax on private sales."""
    rows = []
    for platform, st in state.platforms.iterrows():
        mine = sales[sales["Platform"] == platform]
        stock = mine.loc[mine["Pot"] == "stock", "Taxable_EUR"].sum()
        other = mine.loc[mine["Pot"] == "other", "Taxable_EUR"].sum()
        before = max(st["Stock_Net_EUR"], 0.0) + max(st["Other_Net_EUR"], 0.0)
        after, stock_left, other_left = offset_losses(st["Stock_Net_EUR"] + stock, st["Other_Net_EUR"] + other)
        rows.append({"Platform": platform, "Stock_Gains_EUR": stock, "Other_Gains_EUR": other,
                     "Income_Change_EUR": after - before, "Stock_Pot_After_EUR": max(0.0, -stock_left),
                     "Other_Pot_After_EUR": max(0.0, -other_left)})
    table = pd.DataFrame(rows).set_index("Platform")
    rate, income, allowance = settings.capital_gains_rate, state.capital_so_far, state.allowance
    change = float(table["Income_Change_EUR"].sum())
    tax = rate * (max(0.0, income + change - allowance) - max(0.0, income - allowance))
    left = state.allowance_left
    placed = pd.Series(0.0, index=table.index)
    for platform, increase in table["Income_Change_EUR"].sort_values(ascending=False).items():
        placed[platform] = min(max(increase, 0.0), left - placed.sum())
    table["Allowance_to_Place_EUR"] = placed
    above = (table["Income_Change_EUR"] - placed).clip(lower=0.0)
    below = (-table["Income_Change_EUR"]).clip(lower=0.0)
    share = above / above.sum() if tax > 0 else below / below.sum() if tax < 0 else 0.0 * above
    table["Tax_EUR"] = tax * share
    private = sales.loc[sales["Pot"] == "private", "Taxable_EUR"].sum()
    taxed = lambda gains: settings.personal_rate * gains if gains >= settings.private_threshold else 0.0
    private_tax = taxed(state.private_so_far + private) - taxed(state.private_so_far)
    return table, tax, private_tax


def switch_plan(positions, lots, weights, classes, costs, state, settings, names, today, min_trade, max_iter=50):
    """Orders from today's holdings to the target weights, with their costs and tax.

    positions: classify_positions output; lots: the replay's open lots with the positions' KEY;
    weights: target weight per ticker (final allocation of notebook 10); classes: asset class per
    ticker; costs: trading_costs; state: tax_history.TaxYear; settings: TaxSettings; names:
    ticker_names; today: trade date (holding periods count to it); min_trade: smallest trade (EUR).

    RealEstate stays as it is. The rest of the modelled value, after the costs and the tax, is split
    by the target weights outside RealEstate: the class Bond's share is held as cash plus the bonds
    kept (they are not sold), the other tickers are sold or bought to their targets. Holdings are
    the lots, valued at the positions' prices. Trades below min_trade are skipped. The costs depend
    on the trades and the trades on the money the costs leave, so the plan is solved as a short
    fixed point, like a rebalance in notebook 10."""
    pos = positions.assign(Price_EUR=positions["Current Price (EUR)"])
    traded = pos[pos["Role"] == "traded"]
    held = lots.merge(traded[KEY + ["Ticker", "Price_EUR"]], on=KEY)
    current = (held["Units"] * held["Price_EUR"]).groupby(held["Ticker"]).sum()
    real_estate = float(pos.loc[pos["Asset_Class"] == "RealEstate", "Value_EUR"].sum())
    kept_bonds = float(pos.loc[(pos["Role"] == "kept") & (pos["Asset_Class"] == "Bond"), "Value_EUR"].sum())
    platforms = costs.index.drop(ANY)
    cash_rows = pos[pos["Role"] == "cash"]
    cash_platform = cash_rows["Security Name"].map({f"Cash {p}": p for p in platforms})   # the engine's naming
    assert cash_platform.notna().all(), \
        f"cash of unknown platforms: {cash_rows['Security Name'][cash_platform.isna()].tolist()}"
    cash_before = cash_rows["Value_EUR"].groupby(cash_platform).sum().reindex(platforms, fill_value=0.0)
    modelled = real_estate + kept_bonds + cash_before.sum() + current.sum()

    w = weights.reindex(classes.index).fillna(0.0)
    free = w[classes != "RealEstate"]
    bond = (classes[free.index] == "Bond").to_numpy()
    assert free[~bond].sum() > 0, "the final allocation holds nothing outside RealEstate and Bond"
    bond_share = float(free[bond].sum() / free.sum())
    asset_w = free[~bond] / free[~bond].sum()

    # purchases: on the platform holding most units of the asset, else your choice (ANY)
    units_by = held.groupby(["Ticker", "Platform"] + KEY)["Units"].sum().reset_index()
    home = units_by.sort_values("Units").drop_duplicates("Ticker", keep="last").set_index("Ticker")
    price = held.drop_duplicates("Ticker").set_index("Ticker")["Price_EUR"]

    def orders_for(sales, buys):
        sells = (sales.groupby(["Platform", "Ticker"] + KEY, as_index=False)
                 .agg(Units=("Units", "sum"), Amount_EUR=("Gross_EUR", "sum"), Fee_EUR=("Fee_EUR", "sum"),
                      Spread_EUR=("Spread_EUR", "sum")).assign(Side="Sell"))
        where = home.reindex(buys.index)
        new = names.reindex(buys.index)
        platform = where["Platform"].fillna(ANY)
        c = costs.loc[platform]
        purchases = pd.DataFrame({"Side": "Buy", "Platform": platform, "Ticker": buys.index,
                                  "ISIN": where["ISIN"].fillna(new["ISIN"]),
                                  "Security Name": where["Security Name"].fillna(new["Security Name"]),
                                  "Units": buys / price.reindex(buys.index), "Amount_EUR": buys,
                                  "Fee_EUR": c["Fee_per_Order_EUR"].to_numpy(),
                                  "Spread_EUR": c["Spread"].to_numpy() * buys.to_numpy()})
        numbers = ["Units", "Amount_EUR", "Fee_EUR", "Spread_EUR"]
        orders = pd.concat([sells, purchases], ignore_index=True)
        return orders[["Side", "Platform", "Ticker"] + KEY + numbers].astype(dict.fromkeys(numbers, float))

    def plan_for(cost):
        investable = modelled - real_estate - cost
        bond_target = max(bond_share * investable, kept_bonds)
        target = asset_w * (investable - bond_target)
        trade = target.sub(current, fill_value=0.0)
        trade[trade.abs() < min_trade] = 0.0
        rows = [dict(r, Ticker=t) for t, amount in (-trade[trade < 0]).items()
                for r in _sell(amount, traded[traded["Ticker"] == t], held, today)]
        sales = _with_costs(pd.DataFrame(rows), costs) if rows else pd.DataFrame(columns=SALE_COLUMNS)
        return bond_target, target, trade, sales

    def total_cost(orders, tax, private_tax):
        return float(orders["Fee_EUR"].sum() + orders["Spread_EUR"].sum()) + tax + private_tax

    cost, settled = 0.0, False
    for _ in range(max_iter):
        bond_target, target, trade, sales = plan_for(cost)
        buys = trade[trade > 0]
        orders = orders_for(sales, buys)
        taxes, tax, private_tax = switch_taxes(sales, state, settings)
        new_cost = total_cost(orders, tax, private_tax)
        settled, cost = abs(new_cost - cost) < _CENT, new_cost
        if settled:
            break
    if not settled:
        warnings.warn(f"the costs of the switch did not settle in {max_iter} rounds; the cash after the switch "
                      f"absorbs the difference", stacklevel=2)

    # skipped small trades leave the cash a little off target; purchases never spend more than there is
    sold_net = float(sales["Proceeds_EUR"].sum()) if len(sales) else 0.0
    bought = orders.loc[orders["Side"] == "Buy"]
    free_cash = cash_before.sum() + sold_net - float((bought["Amount_EUR"] + bought["Fee_EUR"]
                                                       + bought["Spread_EUR"]).sum()) - tax - private_tax
    if free_cash < -_CENT:
        rates = costs.loc[bought["Platform"]]
        outlay = float((bought["Amount_EUR"].to_numpy() * (1 + rates["Spread"]).to_numpy()).sum())
        assert outlay > -free_cash, "the cash does not cover the costs of the switch: lower min_trade"
        buys = buys * (1 + free_cash / outlay)
        trade.loc[buys.index] = buys
        orders = orders_for(sales, buys)
        cost = total_cost(orders, tax, private_tax)

    side = (orders.groupby(["Platform", "Side"])["Amount_EUR"].sum().unstack(fill_value=0.0)
            .reindex(columns=["Sell", "Buy"], fill_value=0.0))
    cash = pd.DataFrame({"Cash_Before_EUR": cash_before, "Sales_EUR": side["Sell"], "Purchases_EUR": side["Buy"],
                         "Fees_EUR": orders.groupby("Platform")["Fee_EUR"].sum(),
                         "Spread_EUR": orders.groupby("Platform")["Spread_EUR"].sum(),
                         "Tax_EUR": taxes["Tax_EUR"]}).fillna(0.0)
    cash = cash.reindex(list(platforms) + ([ANY] if ANY in cash.index else []))
    cash["Cash_After_EUR"] = cash["Cash_Before_EUR"] + cash["Sales_EUR"] - cash["Purchases_EUR"] \
        - cash["Fees_EUR"] - cash["Spread_EUR"] - cash["Tax_EUR"]
    cash.index.name = "Platform"
    cash_after = float(cash["Cash_After_EUR"].sum())

    name_of = held.drop_duplicates("Ticker").set_index("Ticker")["Security Name"].combine_first(names["Security Name"])
    targets = pd.DataFrame({"Security_Name": name_of.reindex(trade.index), "Asset_Class": classes.reindex(trade.index),
                            "Current_EUR": current.reindex(trade.index).fillna(0.0),
                            "Target_EUR": target.reindex(trade.index).fillna(0.0), "Trade_EUR": trade})
    targets = targets[(targets["Current_EUR"] > 0) | (targets["Target_EUR"] > 0)].sort_values("Trade_EUR")
    targets.index.name = "Ticker"

    after_traded = current.add(trade, fill_value=0.0)
    now = current.groupby(classes.reindex(current.index)).sum().add(
        pd.Series({"RealEstate": real_estate, "Bond": kept_bonds + cash_before.sum()}), fill_value=0.0)
    after = after_traded.groupby(classes.reindex(after_traded.index)).sum().add(
        pd.Series({"RealEstate": real_estate, "Bond": kept_bonds + cash_after - private_tax}), fill_value=0.0)
    class_table = pd.DataFrame({"Now": now / now.sum(), "Target": w.groupby(classes).sum(),
                                "After": after / after.sum()}).fillna(0.0)
    class_table.index.name = "Asset_Class"

    change = float(taxes["Income_Change_EUR"].sum())
    left_after = max(0.0, state.allowance - state.capital_so_far - change)
    summary = pd.Series({
        "Modelled_Value_EUR": modelled, "Orders": len(orders),
        "Sales_EUR": float(sales["Gross_EUR"].sum()) if len(sales) else 0.0, "Purchases_EUR": float(buys.sum()),
        "Fees_EUR": float(orders["Fee_EUR"].sum()), "Spread_EUR": float(orders["Spread_EUR"].sum()),
        "Tax_Capital_Income_EUR": tax, "Tax_Private_Sales_EUR": private_tax,
        "Total_Cost_EUR": cost, "Cost_Percent_of_Value": 100 * cost / modelled,
        "Allowance_Left_Before_EUR": state.allowance_left,
        "Allowance_Used_by_Switch_EUR": state.allowance_left - left_after,
        "Cash_Before_EUR": float(cash_before.sum()), "Cash_After_EUR": cash_after,
        "Cash_Target_EUR": bond_target - kept_bonds})
    return SwitchPlan(targets, orders, sales, taxes, cash, class_table, summary)


def break_even_years(value, fees_and_spread, tax, advantages):
    """Years until the switch has paid for itself, if the new portfolio grows by a factor (1 + a) a
    year more than the current one would (a = 0.01: about one percentage point more return a year):
    ln(V / (V - lost)) / ln(1 + a). Two bounds: only the fees and spread are lost (the tax would have
    been due at a later sale anyway), or the tax is lost as well (you would never have sold)."""
    years = lambda lost, a: float(np.log(value / (value - lost)) / np.log1p(a)) if lost > 0 else 0.0
    return pd.DataFrame({"Years_Fees_and_Spread": [years(fees_and_spread, a) for a in advantages],
                         "Years_Including_Tax": [years(fees_and_spread + tax, a) for a in advantages]},
                        index=pd.Index(advantages, name="Advantage_per_Year"))
