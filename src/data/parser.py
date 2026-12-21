import re
import csv
import pdfplumber
import pandas as pd
from pathlib import Path

"""
Broker Statement Extraction Module
----------------------------------
Multi-Source Broker Statement Parser
Standardizes financial data (buys, sells, dividends; for source C also interest and cash movements)
from PDF & CSV exports into unified EUR metrics.
"""

def clean_decimal(val):
    if not val: return "0.00"
    val = re.sub(r'[^\d.,-]', '', val)
    if not val: return "0.00"
    if ',' in val and '.' in val:
        if val.rfind('.') > val.rfind(','): val = val.replace(',', '')
        else: val = val.replace('.', '').replace(',', '.')
    elif ',' in val:
        val = val.replace(',', '.')
    try:
        return f"{float(val):.2f}"
    except:
        return "0.00"

def extract_data_from_searchable_pdf(file_path):
    data = {
        "file_original": file_path.name, 
        "date": "00.00.0000", 
        "isin": "UnknownISIN", 
        "security_name": "Unknown", 
        "type": "UnknownType", 
        "quantity": "0.00", 
        "price": "0.00", 
        "currency": "EUR", 
        "tax_withheld": "0.00", 
        "broker_fee": "0.00",
        "dividend_after_taxes": "0.00"
    }

    try:
        with pdfplumber.open(file_path) as pdf:
            # 1. PAGE SELECTION
            target_page = pdf.pages[0]
            if len(pdf.pages) > 1:
                p1_text = pdf.pages[0].extract_text() or ""
                if any(word in p1_text for word in ["Ausschüttung", "Wertpapier", "Kauf"]):
                    # If p1 is German or looks like a cover, check if p2 is cleaner English
                    target_page = pdf.pages[1]
            
            text = target_page.extract_text()
            if not text: return {**data, "status": "Error", "msg": "No text layer"}
            lines = text.split('\n')

            # 2. TRANSACTION TYPE & DATE (Search full page text)
            if re.search(r"Purchase|Kauf", text, re.I): data['type'] = "buy"
            elif re.search(r"Distribution|Dividende|Ausschüttung|Sie haben eine Dividende erhalten", text, re.I): data['type'] = "dividend"
            elif re.search(r"Sell|Verkauf", text, re.I): data['type'] = "sell"
            
            date_match = re.search(r"(\d{2}\.\d{2}\.\d{4})", text)
            if date_match: data['date'] = date_match.group(1)

            # --- 3. ISIN & SECURITY NAME  ---     
            # STEP A: Try specific German DE Logic first
            isin_match = re.search(r"\b(DE[A-Z0-9]{10,14})\b", text)
            if isin_match:
                raw_found = isin_match.group(1)
                data['isin'] = raw_found[:12] .replace('O', '0')
                
                for i, line in enumerate(lines):
                    if raw_found in line:
                        name_part = line.split(raw_found)[0].strip()
                        name_part = re.sub(r'ISIN|Wertpapier|Security|Name|Description', '', name_part, flags=re.I).strip()
                        
                        if len(name_part) < 3 and i > 0:
                            data['security_name'] = lines[i-1].strip().replace(" ", "_")
                        else:
                            data['security_name'] = name_part.replace(" ", "_")
                        break

            # STEP B: Anchor-Based Logic (Header on one line, Name/ISIN on the next)
            if data['isin'] == "UnknownISIN":
                found_by_anchor = False
                for i, line in enumerate(lines):
                    # 1. Look for the anchor header
                    if re.search(r'Wertpapier\s+ISIN|Security\s+ISIN', line, flags=re.I):
                        if i + 1 < len(lines):
                            target_line = lines[i+1].strip()
                            
                            # 2. Extract ISIN from the next line (allowing for OCR noise up to 14 chars)
                            isin_match = re.search(r'([A-Z]{2}[A-Z0-9]{10,12})', target_line)
                            
                            if isin_match:
                                full_match = isin_match.group(1)
                                
                                # Take 12 chars, force the last digit (Check Digit) to be numeric
                                raw_12 = full_match[:12]
                                data['isin'] = raw_12[:11] + raw_12[11].replace('O', '0')
                                
                                # 3. Extract Name: everything before the ISIN on that same line
                                name_part = target_line.split(full_match)[0].strip()
                                
                                # Clean Name: Remove common headers and German legal suffixes (INH, O.N.)
                                name_part = re.sub(r'ISIN|Wertpapier|Security|Name|Description|INH|O\.N\.', '', name_part, flags=re.I).strip()
                                
                                # If the name part is empty on this line, try the line above the header
                                if len(name_part) < 2 and i > 0:
                                    data['security_name'] = lines[i-1].strip().replace(" ", "_")
                                else:
                                    data['security_name'] = name_part.replace(" ", "_")
                                
                                found_by_anchor = True
                                break
                
                # --- UNIVERSAL FALLBACK ---
                # Only runs if the "Wertpapier ISIN" header logic fails
                if not found_by_anchor:
                    isin_match = re.search(r"\b([A-Z]{2}[A-Z0-9]{10,14})\b", text)
                    if isin_match:
                        full_match_str = isin_match.group(1)
                        # Standardize to 12 chars and fix last digit
                        raw_12 = full_match_str[:12]
                        data['isin'] = raw_12[:11] + raw_12[11].replace('O', '0')
                        
                        for i, line in enumerate(lines):
                            if full_match_str in line:
                                if len(line.strip()) < 25 and i > 0:
                                    data['security_name'] = lines[i-1].strip().replace(" ", "_")
                                else:
                                    # Split by keywords and take the left side
                                    parts = re.split(r'ISIN|Wertpapier|Security|Description', line, flags=re.I)
                                    name_raw = parts[0].strip()
                                    name_clean = re.sub(r'INH|O\.N\.', '', name_raw, flags=re.I).strip()
                                    data['security_name'] = name_clean.replace(" ", "_")
                                break
            
            # Clean up any trailing dots or noise from security name
            if data['security_name'] != "Unknown":
                data['security_name'] = re.sub(r'INH|O\.N\.', '', data['security_name'], flags=re.I).strip('_').strip('.')

            # 4. QUANTITY & PRICE
            for i, line in enumerate(lines):
                if re.search(r"Nominal|Anzahl|Quantity|Units", line, re.I):
                    if i + 1 < len(lines):
                        next_line = lines[i+1]
                        nums = re.findall(r"[\d,.]+", next_line)
                        nums = [n for n in nums if len(n) > 1 and not re.match(r'^\d{2}\.\d{2}\.\d{4}$', n)]
                        if len(nums) >= 2:
                            data['quantity'] = clean_decimal(nums[0])
                            data['price'] = clean_decimal(nums[1])
                    break

            # 5. TAXES & FEES
            total_tax = 0.0
            for line in lines:
                if re.search(r"Broker service fee|Commission", line, re.I):
                    f_match = re.search(r"([\d,.]+)", line)
                    if f_match: data['broker_fee'] = clean_decimal(f_match.group(1)) 
                
                if re.search(r"Capital gains tax|Solidarity surcharge|German withholding tax|Quellensteuer|Kirchensteuer", line, re.I):
                    t_nums = re.findall(r"[\d,.]+", line)
                    if t_nums:
                        total_tax += float(clean_decimal(t_nums[-1]))
            
            data['tax_withheld'] = f"{total_tax:.2f}"

            # Only extract for dividends; keep as 0.00 for buy/sell
            # 6. FINAL DATE, CURRENCY & NET DIVIDEND
            for i, line in enumerate(lines):
                if re.search(r"Value date|Amount credited|Betrag zu Ihren Gunsten", line, re.I):
                    if i + 1 < len(lines):
                        next_line = lines[i+1].strip()
                        net_match = re.search(r"(\d{2}\.\d{2}\.\d{4})\s+([\d,.]+)\s+([A-Z]{3})", next_line)
                        if net_match:
                            data['date'] = net_match.group(1)
                            data['currency'] = net_match.group(3)
                            
                            # Only save the money amount to 'dividend_after_taxes' if it's a dividend
                            if data['type'] == "dividend":
                                data['dividend_after_taxes'] = clean_decimal(net_match.group(2))
                            else:
                                data['dividend_after_taxes'] = "0.00"
                            break


            # Name Clean up (Removes INH, O.N. and leading/trailing underscores/dots)
            if data['security_name'] != "Unknown":
                data['security_name'] = re.sub(r'INH|O\.N\.', '', data['security_name'], flags=re.I).strip('_').strip('.')

            return data

    except Exception as e:
        return {**data, "status": "Error", "msg": str(e)}


# for source b
# Only two kinds of source B files are parsed: contract notes (buy / sell) and corporate actions (dividends).
# File names come in two styles, '2026-01-31-Contract-note-<ISIN>.pdf' (older) and
# '<ID>_2026-01-31 Contract note <ISIN>.pdf' (newer); every other file (e.g. Cost information) is not parsed.
# trade line, e.g. 'Buy <name> 20.00 pc. 1,234.50 EUR 24,690.00 EUR': name (may contain digits), quantity,
# price, price currency, amount, amount currency
SOURCE_B_TRADE = re.compile(
    r"\b(Buy|Sell)\s+(.+?)\s+([\d.,]+)\s+pc\.\s+([\d.,]+)\s+([A-Z]{3})\b(?:\s+([\d.,]+)\s+([A-Z]{3})\b)?")
# dividend line, e.g. '<booking date><value date> Credit 0.25 EUR 5 1.25 EUR': amount per share, its currency,
# entitled quantity, gross amount, its currency
SOURCE_B_CREDIT = re.compile(r"\bCredit\s+([\d.,]+)\s+([A-Z]{3})\s+([\d.,]+)\s+(-?[\d.,]+)\s+([A-Z]{3})")
# settlement line of a document, e.g. 'Debit 47.79 EUR', 'Credit 99.43 EUR' or 'Total 0.92 EUR'
SOURCE_B_FINAL = re.compile(r"(Total|Debit|Credit)\s+([\d.,]+)\s+([A-Z]{3})$")
# tax lines, added up: German taxes ('Taxes -0.33 EUR') and foreign withholding tax ('Foreign withholding tax -0.68 EUR')
SOURCE_B_TAX = re.compile(r"(Taxes|Foreign withholding tax)\s+(-?[\d.,]+)\s+[A-Z]{3}$")


def source_b_kind(filename):
    """'contract_note', 'corporate_action' or None (not parsed) from a source B file name.
    '-', '_' and spaces between words count as the same, so old and new file names both work."""
    name = re.sub(r"[\s_-]+", " ", filename).lower()
    if "contract note" in name:
        return "contract_note"
    if "corporate action" in name:
        return "corporate_action"
    return None


def _b_number(val):
    """Float from a source B number; these documents write ',' as thousands separator ('1,234.50')."""
    return float(val.replace(",", ""))


def extract_source_b(file_path, text):
    """One record from the first page of a source B contract note or corporate-actions file.

    The file kind decides what is read: a contract note only as a buy / sell, a corporate action only
    as a dividend (a sell's 'Credit' line is the sale proceeds, not a dividend). Date and ISIN come from
    the file name. Quantity and price keep their decimals (fractional shares); money is rounded to cents.
    Tax lines are added up. A dividend paid in a foreign currency gets its price in EUR (gross amount in EUR /
    quantity). A file whose trade or credit line is not found keeps type 'UnknownType', so it can be spotted."""
    kind = source_b_kind(file_path.name)
    data = {
        "file_original": file_path.name,
        "date": "00.00.0000",
        "isin": "Unknown",
        "security_name": "Unknown",
        "type": "UnknownType",
        "quantity": "0.00",
        "price": "0.00",
        "currency": "EUR",
        "tax_withheld": "0.00",
        "broker_fee": "0.00",
        "dividend_after_taxes": "0.00"
    }

    # 1. Date and ISIN from the file name ('YYYY-MM-DD' followed later by the ISIN, both name styles)
    file_match = re.search(r"(\d{4}-\d{2}-\d{2}).*?([A-Z]{2}[A-Z0-9]{10})", file_path.name)
    if file_match:
        data['date'] = file_match.group(1)
        data['isin'] = file_match.group(2)

    taxes = 0.0
    for line in text.split('\n'):
        line = line.strip()

        # 2. CONTRACT NOTE: the first trade line gives type, name, quantity, price and currency
        if kind == "contract_note":
            trade = SOURCE_B_TRADE.search(line)
            if trade and data['type'] == "UnknownType":
                data['type'] = trade.group(1).lower()
                data['security_name'] = trade.group(2).strip().replace(" ", "_")
                data['quantity'] = round(_b_number(trade.group(3)), 8)
                data['price'] = round(_b_number(trade.group(4)), 6)
                data['currency'] = trade.group(5)

            fee = re.search(r"Order fees\s+[+-]?([\d.,]+)", line)
            if fee:
                data['broker_fee'] = f"{_b_number(fee.group(1)):.2f}"

        # 3. CORPORATE ACTION: name, then the credit line (per share, quantity) and the total after taxes
        if kind == "corporate_action":
            name = re.search(r"Entitled security\s+(.*)", line)
            if name:
                data['security_name'] = name.group(1).strip().replace(" ", "_")

            credit = SOURCE_B_CREDIT.search(line)
            if credit:
                data['type'] = "dividend"
                data['quantity'] = round(_b_number(credit.group(3)), 8)
                per_share = _b_number(credit.group(1))
                if credit.group(2) != credit.group(5) and data['quantity']:   # e.g. '3.75 DKK ... 2.51 EUR'
                    per_share = _b_number(credit.group(4)) / data['quantity']
                data['price'] = round(per_share, 6)

            total = re.match(r"Total\s+(-?[\d.,]+)\s+[A-Z]{3}", line)
            if total and data['type'] == "dividend":
                data['dividend_after_taxes'] = f"{_b_number(total.group(1)):.2f}"

        # 4. TAXES (both kinds): every tax line counts
        tax = SOURCE_B_TAX.match(line)
        if tax:
            taxes += abs(_b_number(tax.group(2)))

    data['tax_withheld'] = f"{taxes:.2f}"
    return data


def check_source_b(record, text):
    """Problems found when a source B record is checked against the totals printed in its own document;
    an empty list means the record adds up.

    Trades: quantity x price = amount, and amount + fees + taxes (buy) or amount - fees - taxes (sell) =
    the Debit / Credit / Total line. Dividends: amount per share x quantity = gross amount, and gross
    amount - taxes = Total. A cost or tax line the parser does not read therefore shows up as a problem.
    A contract note without a trade line is a problem; a corporate action without a dividend line is not
    (e.g. a split). Amounts in different currencies are not compared; quantity x price may differ from
    the amount by 1 %, because the document rounds the printed price."""
    lines = [line.strip() for line in text.split('\n')]
    record_type = record['type']
    if record_type == "UnknownType":
        return ["no trade line found"] if source_b_kind(record['file_original']) == "contract_note" else []

    quantity, price = float(record['quantity']), float(record['price'])
    fees_and_taxes = float(record['broker_fee']) + float(record['tax_withheld'])
    final = [m for m in map(SOURCE_B_FINAL.match, lines) if m]   # Debit / Credit / Total lines
    problems = []

    def differs(value, expected, relative=0.0):
        return abs(value - expected) > max(0.02, relative * abs(expected))

    if record_type in ("buy", "sell"):
        trade = next((m for m in map(SOURCE_B_TRADE.search, lines) if m), None)
        if trade is None or trade.group(6) is None or not final:
            return ["trade amount or Debit / Credit / Total line not found"]
        amount, amount_currency = _b_number(trade.group(6)), trade.group(7)
        if trade.group(5) == amount_currency and differs(quantity * price, amount, 0.01):
            problems.append(f"quantity x price = {quantity * price:.2f}, but the amount is {amount:.2f}")
        label, settled, settled_currency = final[-1].group(1), _b_number(final[-1].group(2)), final[-1].group(3)
        expected = amount + fees_and_taxes if record_type == "buy" else amount - fees_and_taxes
        if amount_currency == settled_currency and differs(expected, settled):
            sign = "+" if record_type == "buy" else "-"
            problems.append(f"amount {sign} fees and taxes = {expected:.2f}, but {label} is {settled:.2f}")
    else:
        credit = next((m for m in map(SOURCE_B_CREDIT.search, lines) if m), None)
        if credit is None:
            return ["dividend line not found"]
        gross, gross_currency = _b_number(credit.group(4)), credit.group(5)
        if credit.group(2) == gross_currency and differs(quantity * price, gross, 0.01):
            problems.append(f"amount per share x quantity = {quantity * price:.2f}, but the gross amount is {gross:.2f}")
        net = float(record['dividend_after_taxes'])
        net_currency = final[-1].group(3) if final else gross_currency
        if gross_currency == net_currency and differs(gross - fees_and_taxes, net):
            problems.append(f"gross amount - taxes = {gross - fees_and_taxes:.2f}, but Total is {net:.2f}")
    return problems

# for source c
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
    """Float from a number written with '.' or ',' as decimal separator (same rules as
    clean_decimal, but not rounded); NaN if there is no number."""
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

# for source d
ticker_isin_map = {}
def extract_source_d_csv(file_path):
    numeric_filter = re.compile(r"[\d.]+")
    results = []
    
    with open(file_path, mode='r', encoding='utf-8-sig', newline='') as f:
        reader = csv.reader(f, delimiter=',')
        try:
            headers = [col.strip() for col in next(reader)]
        except StopIteration:
            return []
            
        try:
            idx = {name: headers.index(name) for name in ['Time', 'Spend Amount', 'Receive Amount', 'Fee', 'Price', 'Status']}
        except ValueError:
            return []

        i_time, i_spend, i_recv, i_fee, i_price, i_status = idx['Time'], idx['Spend Amount'], idx['Receive Amount'], idx['Fee'], idx['Price'], idx['Status']
        max_idx = max(idx.values())
        
        def quick_numeric(val):
            safe_str = str(val).replace(',', '')
            nums = numeric_filter.findall(safe_str)
            return float(nums[0]) if nums else 0.0

        for row in reader:
            if len(row) <= max_idx:
                continue
                
            # Cast row to string to ensure consistency for regex
            row = [str(cell) for cell in row]
            
            if row[i_status].strip().lower() != 'successful':
                continue
                
            spend_str = row[i_spend].strip()
            receive_str = row[i_recv].strip()
            trans_type = 'buy' if 'EUR' in spend_str.upper() else 'sell'
            
            qty_val = quick_numeric(receive_str) if trans_type == 'buy' else quick_numeric(spend_str)
            price_val = quick_numeric(row[i_price])
            fee_val = quick_numeric(row[i_fee])
            
            receive_parts = receive_str.split()
            ticker = receive_parts[-1] if len(receive_parts) > 1 else "Unknown"
            
            if ticker not in ticker_isin_map:
                new_count = len(ticker_isin_map) + 1
                ticker_isin_map[ticker] = f"Crypto currency {new_count}"
            
            isin_val = ticker_isin_map[ticker]
            
            raw_time = row[i_time].strip()
            try:
                date_part = raw_time.split()[0]
                day, month, year = date_part.split('-')
                formatted_date = f"20{year}-{month}-{day}" if len(year) == 2 else f"{year}-{month}-{day}"
            except Exception:
                formatted_date = raw_time.split()[0] if raw_time else "00.00.0000"

            results.append({
                "file_original": Path(file_path).name,
                "date": formatted_date,
                "isin": isin_val,
                "security_name": ticker,
                "type": trans_type,
                "quantity": qty_val,
                "price": price_val,
                "currency": "EUR",
                
                "tax_withheld": 0.0,
                "broker_fee": fee_val,
                "dividend_after_taxes": 0.0
            })
            
    return results