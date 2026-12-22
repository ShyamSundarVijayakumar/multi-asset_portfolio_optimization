"""Source C: CSV exports with trades, dividends, interest, deposits and withdrawals and corporate actions."""
import re

import pandas as pd


# How each action type of a source C export is recorded. Orders (market, limit, stop) become buy / sell and
# every dividend action (including the broker's dividend corrections) becomes dividend; the rest is listed
# here. Action types that are not covered are skipped and printed, so a new type never goes unnoticed.
SOURCE_C_TYPES = {
    "interest on cash": "interest",      # interest on uninvested cash
    "deposit": "deposit",
    "withdrawal": "withdrawal",
    "result adjustment": "adjustment",   # small cash correction by the broker
    "stock acquisition": "buy",          # shares received in a corporate action, at the price the broker states
    "spin off": "buy",                   # shares of a spun-off company received, at the price the broker states
    "equity rights": "rights_sale",      # subscription rights sold for you: the proceeds are a gain (cost 0)
}
NO_CASH_ACTIONS = ("spin off",)          # shares credited without a cash movement, whatever 'Total' shows
CASH_ONLY_TYPES = ("interest", "deposit", "withdrawal", "adjustment", "dividend")   # may come without an ISIN
# costs charged with a transaction; each has its own currency column, and a layout may lack any of them
SOURCE_C_FEES = ("Currency conversion fee", "French transaction tax", "Stamp duty reserve tax",
                 "Transaction fee", "Finra fee", "Deposit fee")


def _to_float(val):
    """Float from a number written with '.' or ',' as decimal separator (when both appear, the last one
    is the decimal separator), not rounded; NaN if there is no number."""
    val = re.sub(r"[^\d.,eE+-]", "", str(val))
    if "," in val and "." in val:
        val = val.replace(",", "") if val.rfind(".") > val.rfind(",") else val.replace(".", "").replace(",", ".")
    else:
        val = val.replace(",", ".")
    try:
        return float(val)
    except ValueError:
        return float("nan")


def _numbers(df, column):
    """A column as floats, 0 where empty. A column this export layout does not have is all 0;
    text values (e.g. '1.234,56' or 'Not available') are parsed with _to_float."""
    if column not in df:
        return pd.Series(0.0, index=df.index)
    values = df[column]
    if not pd.api.types.is_numeric_dtype(values):
        values = values.map(_to_float)
    return values.astype(float).fillna(0.0)


def _text(df, column):
    """A text column with surrounding spaces removed, '' where empty or missing."""
    if column not in df:
        return pd.Series("", index=df.index)
    return df[column].fillna("").astype(str).str.strip()


def _dates(times):
    """Transaction dates as 'YYYY-MM-DD' from both time formats: newer exports write
    'YYYY-MM-DD HH:MM:SS+00:00' (UTC), older ones 'DD/MM/YYYY HH:MM' (day first)."""
    day = times.astype(str).str.strip().str.split().str[0]
    iso = day.str.match(r"\d{4}-")
    parsed = pd.to_datetime(day.where(iso), format="%Y-%m-%d", errors="coerce")
    parsed = parsed.fillna(pd.to_datetime(day.where(~iso), format="mixed", dayfirst=True, errors="coerce"))
    return parsed.dt.strftime("%Y-%m-%d").fillna("00.00.0000")


def _amount(df):
    """Amount moved per record, in the account currency (EUR): 'Total' in older exports, 'Net Total'
    in the newest ones; where that is empty, 'Gross Total' if it is in EUR."""
    amount = _numbers(df, "Total" if "Total" in df else "Net Total")
    gross_in_eur = _text(df, "Currency (Gross Total)").str.upper().isin(["", "EUR"])
    gross = _numbers(df, "Gross Total").where(gross_in_eur, 0.0)
    return amount.where(amount != 0, gross)


def _source_c_types(action):
    """Record type per row from the lower-case action names; '' for action types that are not covered."""
    mapped = action.map(SOURCE_C_TYPES)
    return (pd.Series("", index=action.index)
            .mask(action.str.contains(r"\bbuy\b"), "buy")
            .mask(action.str.contains(r"\bsell\b"), "sell")
            .mask(action.str.contains("dividend|distribution"), "dividend")
            .mask(mapped.notna(), mapped))


def extract_source_c_csv(file_path):
    """All records of a source C CSV export that matter for the portfolio, with amounts in EUR:
    trades, dividends, interest on cash, deposits and withdrawals, the broker's cash corrections,
    shares received in corporate actions (stock acquisitions, spin-offs) and sold subscription
    rights. Action types that are not covered are skipped and printed.

    Works with every export layout: the time column is 'Time' (older exports) or 'Time (UTC)'
    (newer ones). The amount moved is 'Total', or 'Net Total' in the newest exports; a record
    whose 'Net Total' is empty takes its 'Gross Total' (when that is in EUR). In the newest exports
    'Taxes' replaces 'Withholding tax' (taxes are reported as taxes on every record type, never as
    fees). Columns that only one layout has are not needed. A deposit, withdrawal or interest
    record left without an amount is reported, as it would make the cash balance wrong.

    Corporate actions are recorded exactly as the broker states them: shares that are replaced
    are sold (automatically, by the broker) and the new shares are bought at the stated price.

    Currency conversion: a foreign amount is converted with the row's 'Exchange rate', but the
    export quotes that rate one way for trades (foreign units per EUR, e.g. 1.19 USD) and the
    other way for dividends (EUR per foreign unit, e.g. 0.86). For each row the direction used is
    the one that reproduces the row's EUR 'Total', so any currency and either quote works.
    'Total' is in the account currency (EUR); a dividend's 'Total' is the amount credited, i.e.
    already after withholding tax.

    Cash: 'cash_flow_eur' is each row's effect on the cash held at the broker: purchases and
    withdrawals take money out, sales, deposits, interest and sold rights bring it in, whatever
    sign the export writes; dividends and the broker's corrections keep their sign (a correction
    can be negative). The portfolio engine adds
    these up into the broker's cash balance. Rows without an ISIN (interest, deposits, ...) get
    ISIN 'cash'.

    Precision: share quantities keep 8 decimals and prices 6, as fractional shares are common;
    money amounts are rounded to cents.
    """
    df = pd.read_csv(file_path)
    df.columns = df.columns.str.strip()
    time_col = next((c for c in df.columns if c.startswith("Time")), None)
    if time_col is None or "Action" not in df:
        raise KeyError(f"no 'Action' or 'Time' column in {file_path.name} - unknown export layout")

    action = _text(df, "Action").str.lower()
    trans_type = _source_c_types(action)
    skipped = df.loc[trans_type == "", "Action"].value_counts()
    if not skipped.empty:
        print(f"   {file_path.name}: skipped " + ", ".join(f"'{a}' ({n})" for a, n in skipped.items()))
    keep = trans_type != ""
    df, action, trans_type = df[keep], action[keep], trans_type[keep]
    if df.empty:
        return []

    shares, price, total = _numbers(df, "No. of shares"), _numbers(df, "Price / share"), _amount(df)
    rate = _numbers(df, "Exchange rate").replace(0.0, 1.0)
    no_amount = trans_type.isin(["deposit", "withdrawal", "interest"]) & (total == 0)
    if no_amount.any():
        amount_columns = [c for c in df.columns if c.lower().endswith("total")]
        print(f"   WARNING {file_path.name}: {no_amount.sum()} deposit/withdrawal/interest records have no amount "
              f"in {amount_columns}; the cash balance will be wrong")

    # factor from the row's foreign currency to EUR: 1 / rate or rate, whichever reproduces Total
    gross = shares * price
    divide = ((gross / rate - total).abs() <= (gross * rate - total).abs()) | (total == 0)
    to_eur = (1.0 / rate).where(divide, rate)

    def in_eur(column):
        """A column's amounts in EUR, converted only where its currency column names a foreign
        currency (a foreign tax or fee is in the same currency as the price)."""
        foreign = ~_text(df, f"Currency ({column})").str.upper().isin(["", "EUR"])
        amount = _numbers(df, column)
        return amount.where(~foreign, amount * to_eur)

    # cash at the broker: the direction comes from the record type (exports differ in the sign they write);
    # dividends and corrections keep their sign, share credits without payment move nothing
    money_out = trans_type.isin(["buy", "withdrawal"])
    signed = trans_type.isin(["dividend", "adjustment"])
    cash_flow = total.where(signed, total.abs().where(~money_out, -total.abs()))
    cash_flow = cash_flow.where(~action.isin(NO_CASH_ACTIONS), 0.0)
    is_dividend = trans_type == "dividend"

    # rows without an ISIN: cash records get ISIN 'cash' and name 'Cash', anything else 'Unknown'
    fallback = pd.Series("Unknown", index=df.index).mask(trans_type.isin(CASH_ONLY_TYPES), "cash")
    isin = _text(df, "ISIN").mask(lambda s: s.eq(""), fallback)
    name = _text(df, "Name").mask(lambda s: s.eq(""), fallback.replace("cash", "Cash"))

    out = pd.DataFrame({
        "file_original": file_path.name,
        "date": _dates(df[time_col]),
        "isin": isin,
        "security_name": name.str.replace(" ", "_"),
        "type": trans_type,
        "quantity": shares.round(8),
        "price": in_eur("Price / share").round(6),
        "currency": "EUR",
        "tax_withheld": (in_eur("Withholding tax") + in_eur("Taxes")).round(2),   # 'Taxes': newest exports
        "broker_fee": sum(in_eur(fee) for fee in SOURCE_C_FEES).round(2),
        "dividend_after_taxes": total.where(is_dividend, 0.0).round(2),
        "interest_after_taxes": total.abs().where(trans_type == "interest", 0.0).round(2),
        "cash_flow_eur": cash_flow.round(2) + 0.0,   # + 0.0 turns -0.0 into 0.0
    })
    return out.to_dict("records")
