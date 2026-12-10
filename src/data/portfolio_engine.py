"""
Portfolio Engine
----------------
Turns the platform input files (portfolio_platform1..5_input.csv in PROCESSED_DIR) into the
current portfolio:
  - matches every sale against the oldest purchases (FIFO) per asset and platform for realized
    gains and losses, and sums dividends, interest, withholding taxes and fees per year,
  - adds the uninvested cash of every platform whose records carry cash movements (cash_flow_eur),
  - values open positions with live Yahoo Finance prices; assets entered by hand in
    portfolio_platform5_input.csv (real estate, bonds, physical gold and silver) are valued from
    their annual return or the metal price instead,
  - applies config/portfolio_corrections.csv (wrong ISINs, records missing from the statements)
    and config/Industry_Sector_Country_Fix.csv (sector, industry and country).

Outputs (PROCESSED_DIR): Consolidated_Portfolio_Positions.csv, Overall_PnL_and_Tax_Summary.xlsx and
Data_Issues.csv, the records that need attention, each with how to fix it.
"""
import re
import difflib
import requests
import pandas as pd
import numpy as np
import yfinance as yf
from datetime import datetime
from src.config import (PROCESSED_DIR, CONFIG_DIR, LOCAL_CURRENCY, LOCAL_COUNTRY, LOCAL_FX_COLUMN,
                        GOLD_PURITY_KARAT, METAL_PRICE_FACTOR)

# ==========================================
# CONFIGURATION
# ==========================================
OUTPUT_DIR = PROCESSED_DIR
INPUT_FILES = [OUTPUT_DIR / f"portfolio_platform{i}_input.csv" for i in range(1, 6)]
MANUAL_FILE = INPUT_FILES[-1]     # assets entered by hand: real estate, bonds, physical gold and silver
CORRECTIONS_FILE = CONFIG_DIR / "portfolio_corrections.csv"
Industry_Sector_Country_Fix_FILE = CONFIG_DIR / "Industry_Sector_Country_Fix.csv"
FILE_CSV_OUT = OUTPUT_DIR / "Consolidated_Portfolio_Positions.csv"
FILE_XLSX_OUT = OUTPUT_DIR / "Overall_PnL_and_Tax_Summary.xlsx"
FILE_ISSUES_OUT = OUTPUT_DIR / "Data_Issues.csv"

CORRECTION_COLUMNS = ['wrong_isin', 'correct_isin', 'platform', 'manual_type', 'manual_quantity', 'manual_price',
                      'manual_date', 'security_name']
NUMERIC_COLUMNS = ['quantity', 'price', 'tax_withheld', 'broker_fee', 'dividend_after_taxes', 'interest_after_taxes',
                   'cash_flow_eur', 'annual_return', 'local_fx_rate']
POSITION_COLUMNS = ['ISIN', 'Security Name', 'Last Bought Date', 'Current Quantity', 'Average Buy Price (EUR)',
                    'Current Price (EUR)', 'Native Currency', 'Sector', 'Industry', 'Country', 'Unrealized PnL (EUR)']
ISSUE_COLUMNS = ['Check', 'Platform', 'Security Name', 'ISIN', 'Detail', 'How to fix']
QTY_TOLERANCE = 1e-6              # share quantities below this count as zero (rounding of fractional shares)
UNKNOWN_ISINS = {'', 'nan', 'none', 'unknown', 'unknownisin'}     # placeholders the parsers write (lower case)
TROY_OUNCE_GRAMS = 31.1034768

FX_CACHE = {}


# ==========================================
# CORE UTILITIES
# ==========================================
def clean_metadata_string(val):
    """Removes hidden encoding artifacts like Â, Ä, or non-breaking spaces permanently."""
    if pd.isna(val): return "Unknown"
    s = str(val).strip()
    for bad in ['Â', 'Ä', '\xa0', '\xc2', '\x84', '\xa2']:
        s = s.replace(bad, '')
    return ' '.join(s.split()).strip()

def clean_name(name):
    if pd.isna(name): return "Unknown"
    s = str(name)
    for bad in ['Â', 'Ä', '\xa0', '\xc2']:
        s = s.replace(bad, ' ')
    s = s.lower().replace("_", " ").strip()
    for suffix in [" ag", " gmbh", " plc", " inc", " corp", " se", "(acc)", "(dist)", " class a", " class b"]:
        s = s.replace(suffix, "")
    return ' '.join(s.split()).strip().title()

def clean_numeric_value(val):
    """Cleans currency symbols, percentages, and commas to prevent conversion to 0.0."""
    if pd.isna(val): return 0.0
    s = str(val).strip().replace('€', '').replace('$', '').replace('%', '').replace(' ', '')
    if not s: return 0.0
    if ',' in s and '.' not in s:
        s = s.replace(',', '.')
    elif ',' in s and '.' in s:
        s = s.replace(',', '')
    try:
        return float(s)
    except ValueError:
        return 0.0

def robust_date_parser(date_val):
    date_str = str(date_val).strip()
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y', '%Y/%m/%d'):
        try: return datetime.strptime(date_str, fmt)
        except ValueError: continue
    return pd.NaT

def get_live_fx_rate(from_curr, to_curr="EUR"):
    from_curr = from_curr.upper().strip()
    to_curr = to_curr.upper().strip()
    if from_curr in ["GBP", "GBX"]: from_curr = "GBP"
    if from_curr == to_curr: return 1.0

    pair = f"{from_curr}{to_curr}=X"
    if pair in FX_CACHE: return FX_CACHE[pair]

    try:
        ticker = yf.Ticker(pair)
        rate = ticker.info.get('currentPrice') or ticker.info.get('previousClose')
        if not rate:
            hist = ticker.history(period="1d")
            if not hist.empty: rate = hist['Close'].iloc[-1]
        if rate:
            FX_CACHE[pair] = float(rate)
            return float(rate)
    except Exception: pass
    
    if to_curr != "USD" and from_curr != "USD":
        try:
            rate1 = get_live_fx_rate(from_curr, "USD")
            rate2 = get_live_fx_rate("USD", to_curr)
            return rate1 * rate2
        except: pass
        
    return 1.0

def get_crypto_info_if_applicable(isin: str, name: str):
    if not (isin or "").strip().lower().startswith("crypto currency"): return None
    symbol = (name or "").strip().upper()
    for suf in ("-EUR", "-USD"):
        ticker_sym = f"{symbol}{suf}"
        try:
            t = yf.Ticker(ticker_sym)
            hist = t.history(period="5d")
            if hist.empty: continue
            price = float(hist["Close"].dropna().iloc[-1])
            if price <= 0: continue

            if suf == "-EUR": price_eur = price
            else: price_eur = price * float(get_live_fx_rate("USD", "EUR"))

            return {
                "price": price_eur, "currency": "EUR",
                "sector": "Cryptocurrency", "industry": "Digital Asset", "country": "Decentralized"
            }
        except Exception: continue
    return None

def get_ticker_info(isin, name):
    if isin == "Unknown" and name == "Unknown": return None

    crypto_res = get_crypto_info_if_applicable(isin, name)
    if crypto_res is not None: return crypto_res

    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
    search_queries = []

    if isin != "Unknown" and not isin.lower().startswith("crypto currency"): search_queries.append(isin)
    if name != "Unknown": search_queries.append(name)
        
    for query in search_queries:
        url = f"https://query2.finance.yahoo.com/v1/finance/search?q={query}"
        try:
            res = requests.get(url, headers=headers, timeout=7).json()
            quotes = res.get('quotes', [])
            if not quotes: continue
            
            symbol = quotes[0]['symbol']
            ticker = yf.Ticker(symbol)
            info = ticker.info
            
            raw_price = info.get('currentPrice') or info.get('previousClose') or info.get('regularMarketPrice')
            
            if not raw_price or raw_price == 0.0:
                hist = ticker.history(period="5d")
                if not hist.empty: raw_price = hist['Close'].dropna().iloc[-1]
            
            if not raw_price or raw_price == 0.0: continue
            
            currency = info.get('currency', 'EUR')
            fx_rate = get_live_fx_rate(currency, "EUR")
            
            price_in_eur = (raw_price / 100.0) * fx_rate if currency.upper() in ["GBP", "GBX"] else raw_price * fx_rate
            
            return {
                "price": price_in_eur, "currency": currency,
                "sector": info.get('sector', 'Unknown'), "industry": info.get('industry', 'Unknown'), "country": info.get('country', 'Unknown')
            }
        except Exception: continue
        
    return None

def truncate_4_decimals(val):
    try:
        if pd.isna(val): return 0.0
        # round first: 837.11 * 10000 is 8371099.9999..., which must not truncate to 837.1099
        return np.trunc(round(float(val) * 10000, 6)) / 10000
    except:
        return val


# ==========================================
# INPUT LOADING & CORRECTIONS
# ==========================================
def _platform_name(path):
    """'portfolio_platform3_input.csv' -> 'Platform3', the platform name used in every output."""
    return path.stem.replace("portfolio_", "").replace("_input", "").replace("_", " ").title()


def _platform_key(name):
    """Platform name for matching, so that 'Platform 1', 'platform_1' and 'Platform1' are the same."""
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


MANUAL_PLATFORM = _platform_name(MANUAL_FILE)


def _unknown_isin(isin):
    """True where an ISIN (a column) is missing or a placeholder such as 'Unknown' or 'UnknownISIN'."""
    return isin.isna() | isin.astype(str).str.strip().str.lower().isin(UNKNOWN_ISINS)


def _issue(check, platform, name, isin, detail, fix):
    """One row of Data_Issues.csv."""
    platform = '' if platform in (None, 'Unknown') or pd.isna(platform) else platform
    return {'Check': check, 'Platform': platform, 'Security Name': name, 'ISIN': isin,
            'Detail': detail, 'How to fix': fix}


def load_corrections():
    """config/portfolio_corrections.csv as text, every empty cell 'Unknown' (no file: no corrections).

    A row can (1) replace a wrong ISIN: wrong_isin + correct_isin, on one platform or, without
    platform, on all; (2) give the ISIN of a security by name: security_name + correct_isin (fixes
    records whose ISIN is unknown); (3) add a record missing from the statements: manual_type,
    manual_quantity, manual_price and manual_date (+ security_name, correct_isin, platform).
    """
    if not CORRECTIONS_FILE.exists():
        return pd.DataFrame(columns=CORRECTION_COLUMNS)
    df_corr = pd.read_csv(CORRECTIONS_FILE, dtype=str)
    df_corr.columns = df_corr.columns.str.strip()
    for col in CORRECTION_COLUMNS:
        values = df_corr[col] if col in df_corr else pd.Series('', index=df_corr.index)
        df_corr[col] = values.fillna('').astype(str).str.strip().replace(['', 'nan', 'NaN', 'None'], 'Unknown')
    return df_corr


def load_transactions(df_corr):
    """All platform input files in one table (column 'broker' = platform name), plus the manual
    entries of the corrections file, with wrong ISINs replaced. Also returns, per correction row,
    whether it matched (or added) a record."""
    frames = []
    for f in INPUT_FILES:
        if not f.exists():
            continue
        frame = pd.read_csv(f)
        frame.columns = frame.columns.str.strip()
        rate_columns = [c for c in frame.columns if re.fullmatch(r"eur[a-z]{3}_rate", c.lower())]
        wrong = [c for c in rate_columns if c.lower() != LOCAL_FX_COLUMN]
        if wrong:
            raise ValueError(f"{f.name} has the column '{wrong[0]}', but LOCAL_CURRENCY in .env is "
                             f"'{LOCAL_CURRENCY}': set LOCAL_CURRENCY to the currency of that rate")
        # the EUR -> local currency rate on the purchase date gets one neutral name
        frame = frame.rename(columns={c: 'local_fx_rate' for c in rate_columns})
        frame['broker'] = _platform_name(f)
        frames.append(frame)
    if not frames:
        raise FileNotFoundError("CRITICAL: No input CSV files found.")
    df = pd.concat(frames, ignore_index=True)
    platforms = {_platform_key(name): name for name in df['broker'].unique()}
    applied = pd.Series(False, index=df_corr.index)

    # records missing from the statements, booked on the platform they belong to
    manual = df_corr[(df_corr['manual_type'] != 'Unknown') & (df_corr['manual_quantity'] != 'Unknown')]
    if not manual.empty:
        records = [{
            'security_name': row['security_name'],
            'isin': row['correct_isin'],
            'type': row['manual_type'].lower(),
            'quantity': row['manual_quantity'],
            'price': row['manual_price'],
            'date': row['manual_date'],
            'broker': platforms.get(_platform_key(row['platform']),
                                    'Manual_Adjustment' if row['platform'] == 'Unknown' else row['platform']),
            'tax_withheld': row.get('manual_tax_withheld', 0.0),
            'broker_fee': row.get('manual_broker_fee', 0.0),
            'dividend_after_taxes': row.get('manual_dividend_after_taxes', 0.0),
            'annual_return': row.get('manual_annual_return', 0.0),
            'local_fx_rate': row.get(f'manual_{LOCAL_FX_COLUMN}', 0.0),
        } for _, row in manual.iterrows()]
        df = pd.concat([df, pd.DataFrame(records)], ignore_index=True)
        applied[manual.index] = True

    # wrong ISINs: replaced on the given platform, or on every platform when none is given
    isin = df['isin'].astype(str).str.strip()
    broker_key = df['broker'].map(_platform_key)
    for idx, corr in df_corr[(df_corr['wrong_isin'] != 'Unknown') & (df_corr['correct_isin'] != 'Unknown')].iterrows():
        rows = isin.eq(corr['wrong_isin'])
        if corr['platform'] != 'Unknown':
            rows &= broker_key.eq(_platform_key(corr['platform']))
        df.loc[rows, 'isin'] = corr['correct_isin']
        applied[idx] = applied[idx] or bool(rows.any())
    return df, applied


def normalise_records(df, issues):
    """Readable dates (records without one are dropped and reported), lower-case types, cleaned
    names and numbers. 'has_cash_flow' marks the records that carry a cash movement."""
    df['date'] = df['date'].apply(robust_date_parser)
    for _, row in df[df['date'].isna()].iterrows():
        issues.append(_issue(
            "Unreadable date", row['broker'], str(row.get('security_name')).replace("_", " "), row.get('isin'),
            f"A '{row.get('type')}' record ({row.get('file_original', 'input file')}) has no readable date and is left out",
            "Add the record as a manual entry in config/portfolio_corrections.csv "
            "(manual_type, manual_quantity, manual_price, manual_date)"))
    df = df.dropna(subset=['date']).copy()
    df['type'] = df['type'].astype(str).str.strip().str.lower()
    df['clean_name'] = df['security_name'].apply(clean_name)
    df['year'] = df['date'].dt.year
    df['has_cash_flow'] = df['cash_flow_eur'].notna() if 'cash_flow_eur' in df else False
    for col in NUMERIC_COLUMNS:
        df[col] = df[col].apply(clean_numeric_value) if col in df else 0.0
    # chronological; on the same day sales come before purchases (stable: file order otherwise)
    return df.sort_values(by=['date', 'type'], ascending=[True, False], kind='stable')


def harmonise_isins(df, df_corr, applied):
    """One ISIN per security: a record whose name matches (exactly, or nearly: difflib, cutoff 0.8)
    the name of a record with a known ISIN gets that ISIN; ISINs given by name in the corrections
    file take precedence. Cash records (ISIN 'cash') are left as they are. Adds asset_id (ISIN, or
    the cleaned name when the ISIN is unknown) and group_id (asset per platform)."""
    is_cash = df['isin'].astype(str).eq('cash')
    names = set(df.loc[~is_cash, 'clean_name'])
    name_to_isin = df[~is_cash & ~_unknown_isin(df['isin'])].set_index('clean_name')['isin'].to_dict()

    by_name = df_corr[(df_corr['correct_isin'] != 'Unknown') & (df_corr['security_name'] != 'Unknown')]
    for idx, corr in by_name.iterrows():
        key = clean_name(corr['security_name'])
        name_to_isin[key] = corr['correct_isin']
        matched = key in names or bool(difflib.get_close_matches(key, names, n=1, cutoff=0.8))
        applied[idx] = applied[idx] or matched

    for name in names:
        if name not in name_to_isin:
            matches = difflib.get_close_matches(name, name_to_isin.keys(), n=1, cutoff=0.8)
            if matches:
                name_to_isin[name] = name_to_isin[matches[0]]

    mapped = df['clean_name'].map(name_to_isin)
    df['isin'] = mapped.where(mapped.notna() & ~is_cash, df['isin'])
    by_name_id = _unknown_isin(df['isin']) | df['isin'].astype(str).str.lower().eq('crypto currency')
    df['asset_id'] = np.where(by_name_id, df['clean_name'], df['isin'].astype(str))
    df['group_id'] = df['asset_id'] + "_" + df['broker'].astype(str)
    return df


# ==========================================
# FIFO MATCHING, CASH & VALUATION
# ==========================================
def match_fifo(df, issues):
    """FIFO matching per asset and platform. Returns the open lots per group, the closed-positions
    log, the yearly income and tax records, and the PnL summary."""
    raw_active, closed_log, yearly = [], [], []
    pnl = {k: 0.0 for k in ['Realized Gains (EUR)', 'Realized Losses / Harvestable (EUR)',
                            'Total Broker Fees Paid (EUR)']}

    def book(row, isin, name, broker, qty, sell_price, avg_buy_price):
        result = (sell_price - avg_buy_price) * qty
        pnl['Realized Gains (EUR)' if result > 0 else 'Realized Losses / Harvestable (EUR)'] += result
        closed_log.append({
            'ISIN': isin, 'Security Name': name, 'Broker': broker, 'Sell Date': row['date'].strftime('%Y-%m-%d'),
            'Quantity Sold': qty, 'Sell Price (EUR)': sell_price, 'Average Buy Price (EUR)': avg_buy_price,
            'Total Profit or Loss (EUR)': result})

    for _, group in df.groupby('group_id'):
        fifo_queue = []
        broker = group['broker'].iloc[0]
        isin = group['isin'].iloc[0]
        raw_name = group['security_name'].iloc[0]
        display_name = str(raw_name).replace("_", " ") if pd.notna(raw_name) else "Unknown"
        last_buy_date = pd.NaT

        for _, row in group.iterrows():
            qty, price, kind = row['quantity'], row['price'], row['type']
            pnl['Total Broker Fees Paid (EUR)'] += row['broker_fee']
            if row['tax_withheld'] > 0:
                yearly.append(('Total Taxes Withheld', row['year'], row['tax_withheld']))

            if kind == 'buy':
                fifo_queue.append({'qty': qty, 'price': price, 'date': row['date'],
                                   'annual_return': row['annual_return'], 'local_fx_rate': row['local_fx_rate']})
                last_buy_date = row['date']
            elif kind == 'sell':
                qty_to_sell, cost_sold = qty, 0.0
                while qty_to_sell > 0 and fifo_queue:
                    oldest = fifo_queue[0]
                    if oldest['qty'] < qty_to_sell or np.isclose(oldest['qty'], qty_to_sell, atol=QTY_TOLERANCE):
                        cost_sold += oldest['qty'] * oldest['price']
                        qty_to_sell -= oldest['qty']
                        fifo_queue.pop(0)
                    else:
                        cost_sold += qty_to_sell * oldest['price']
                        oldest['qty'] -= qty_to_sell
                        qty_to_sell = 0
                sold = qty - max(qty_to_sell, 0.0)
                if sold > 0:
                    book(row, isin, display_name, broker, sold, price, cost_sold / sold)
                if qty_to_sell > QTY_TOLERANCE:
                    issues.append(_issue(
                        "Sold more than held", broker, display_name, isin,
                        f"Sale of {qty:g} on {row['date']:%Y-%m-%d}, but only {sold:g} were held: "
                        f"the remaining {qty_to_sell:g} are left out",
                        "A purchase is missing (or was made on the same day as the sale): check that every "
                        "statement was parsed, or add it as a manual entry in config/portfolio_corrections.csv"))
            elif kind == 'rights_sale':
                # sold subscription rights: the proceeds are a gain, the holding itself is unchanged
                book(row, isin, display_name, broker, qty, price, 0.0)
            elif kind == 'dividend' and row['dividend_after_taxes'] != 0:
                yearly.append(('Dividends Collected', row['year'], row['dividend_after_taxes']))
            elif kind == 'interest' and row['interest_after_taxes'] != 0:
                yearly.append(('Interest Collected', row['year'], row['interest_after_taxes']))

        remaining_qty = sum(lot['qty'] for lot in fifo_queue)
        if remaining_qty > QTY_TOLERANCE:
            buys = group[group['type'] == 'buy']
            raw_active.append({
                'ISIN': isin if pd.notnull(isin) else 'Unknown',
                'Security Name': display_name,
                'Asset_ID': group['asset_id'].iloc[0],
                'Broker': broker,
                'Is_Manual': broker == MANUAL_PLATFORM,
                'Last Bought Date': last_buy_date,
                'Current Quantity': remaining_qty,
                'Initial Purchase Price': buys['price'].iloc[-1] if not buys.empty else fifo_queue[0]['price'],
                'Annual_Return_Rate': fifo_queue[0]['annual_return'],
                'Local_FX_Rate': fifo_queue[0]['local_fx_rate'],
                'Total Cost Basis Value': sum(lot['qty'] * lot['price'] for lot in fifo_queue),
            })
    return raw_active, closed_log, yearly, pnl


def consolidate_positions(raw_active):
    """Open positions of the same asset on different platforms combined into one position."""
    consolidated = []
    if not raw_active:
        return consolidated
    for _, group in pd.DataFrame(raw_active).groupby('Asset_ID'):
        total_qty = group['Current Quantity'].sum()
        total_cost = group['Total Cost Basis Value'].sum()
        max_date = group['Last Bought Date'].max()
        consolidated.append({
            'ISIN': group['ISIN'].iloc[0],
            'Security Name': group['Security Name'].iloc[0],
            'Last Bought Date': max_date.strftime('%Y-%m-%d') if pd.notnull(max_date) else 'Unknown',
            'Current Quantity': total_qty,
            'Average Buy Price (EUR)': total_cost / total_qty if total_qty > 0 else group['Initial Purchase Price'].iloc[0],
            'Native_Fallback_Price': group['Initial Purchase Price'].iloc[0],
            'Annual_Return_Rate': group['Annual_Return_Rate'].iloc[0],
            'Local_FX_Rate': group['Local_FX_Rate'].iloc[0],
            'Is_Manual': bool(group['Is_Manual'].any()),
            'Platforms': ", ".join(sorted(group['Broker'].unique())),
        })
    return consolidated


def load_metadata_fixes():
    """Sector, industry and country per ISIN and per cleaned name from Industry_Sector_Country_Fix.csv."""
    fixes = {}
    if Industry_Sector_Country_Fix_FILE.exists():
        df_fix = pd.read_csv(Industry_Sector_Country_Fix_FILE, encoding='latin-1')
        df_fix.columns = df_fix.columns.str.strip()
        for _, row in df_fix.iterrows():
            meta = {k: clean_metadata_string(row.get(k, 'Unknown')) for k in ('sector', 'industry', 'country')}
            f_isin = str(row.get('isin', '')).strip().upper()
            f_name = clean_name(row.get('security_name', row.get('name', '')))
            if f_isin and f_isin != 'NAN':
                fixes[f_isin] = meta
            if f_name and f_name != 'Unknown':
                fixes[f_name] = meta
    return fixes


def value_manual_asset(asset):
    """Price of an asset entered by hand in the manual file: real estate and bonds grow at their
    annual return since the last purchase (in the local currency when a local FX rate was given,
    converted to EUR at today's rate); physical gold and silver follow the world price per gram,
    adjusted for purity and local price level (GOLD_PURITY_KARAT, METAL_PRICE_FACTOR in .env).
    None for anything else, which is then valued like any listed asset."""
    name_lower = asset['Security Name'].lower()
    isin_upper = str(asset['ISIN']).upper().strip()
    is_real_estate = "real estate" in name_lower or isin_upper in ["REAL_ESTATE", "REAL ESTATE"]
    is_bond = "bond" in name_lower or isin_upper in ["BONDS", "BOND"]

    if is_real_estate or is_bond:
        days_held = 0
        if asset['Last Bought Date'] != 'Unknown':
            days_held = max((datetime.now() - datetime.strptime(asset['Last Bought Date'], '%Y-%m-%d')).days, 0)
        growth = (1 + asset['Annual_Return_Rate'] / 100.0) ** (days_held / 365.25)
        fx_rate = asset['Local_FX_Rate']
        if fx_rate > 0:
            price = asset['Average Buy Price (EUR)'] * fx_rate * growth * get_live_fx_rate(LOCAL_CURRENCY, "EUR")
            currency = LOCAL_CURRENCY
        else:
            price = asset['Average Buy Price (EUR)'] * growth
            currency = "EUR"
        return {'price': price, 'currency': currency,
                'sector': 'Real Estate' if is_real_estate else 'Fixed Income',
                'industry': 'Property' if is_real_estate else 'Bonds',
                'country': LOCAL_COUNTRY if fx_rate > 0 else 'Unknown'}

    if isin_upper in ["GC=F", "SI=F"] or "physical gold" in name_lower or "physical silver" in name_lower:
        is_gold = "gold" in name_lower or isin_upper == "GC=F"
        try:
            hist = yf.Ticker("GC=F" if is_gold else "SI=F").history(period="5d")
            usd_per_ounce = float(hist["Close"].dropna().iloc[-1]) if not hist.empty else 0.0
        except Exception:
            usd_per_ounce = 0.0
        if usd_per_ounce > 0:
            usd_per_gram = usd_per_ounce / TROY_OUNCE_GRAMS * (GOLD_PURITY_KARAT / 24.0 if is_gold else 1.0)
            return {'price': usd_per_gram * METAL_PRICE_FACTOR * get_live_fx_rate("USD", "EUR"), 'currency': 'USD',
                    'sector': 'Commodities', 'industry': 'Precious Metals', 'country': 'Global'}
    return None


def value_positions(positions, issues):
    """Current price, sector, industry, country and unrealized PnL of every open position. The fix
    file's sector, industry and country take precedence; without any price, the last purchase
    price is kept (unrealized PnL 0) and the position is reported."""
    fixes = load_metadata_fixes()
    print("Connecting to live metric streams...")
    for asset in positions:
        meta = fixes.get(str(asset['ISIN']).upper().strip(), fixes.get(clean_name(asset['Security Name']), {}))
        sector, industry, country = (meta.get(k, 'Unknown') for k in ('sector', 'industry', 'country'))

        quote = value_manual_asset(asset) if asset['Is_Manual'] else None
        if quote is None:
            quote = get_ticker_info(asset['ISIN'], asset['Security Name'])
        if quote is None:
            asset.update({'Current Price (EUR)': asset['Native_Fallback_Price'], 'Native Currency': 'EUR',
                          'Sector': sector, 'Industry': industry, 'Country': country, 'Unrealized PnL (EUR)': 0.0})
            issues.append(_issue(
                "No live price", asset['Platforms'], asset['Security Name'], asset['ISIN'],
                "No price found: valued at its last purchase price, with an unrealized PnL of 0",
                "Check the ISIN (correct it in config/portfolio_corrections.csv); a security that Yahoo "
                "Finance does not list keeps its last purchase price"))
            continue
        asset.update({
            'Current Price (EUR)': quote['price'], 'Native Currency': quote['currency'],
            'Sector': sector if sector != 'Unknown' else quote['sector'],
            'Industry': industry if industry != 'Unknown' else quote['industry'],
            'Country': country if country != 'Unknown' else quote['country'],
            'Unrealized PnL (EUR)': (quote['price'] - asset['Average Buy Price (EUR)']) * asset['Current Quantity'],
        })


def cash_positions(df, issues):
    """Uninvested cash of every platform whose records carry cash movements: the sum of
    cash_flow_eur. A negative sum means records are missing; it is reported and left out."""
    positions = []
    for broker, rows in df[df['has_cash_flow']].groupby('broker'):
        balance = round(rows['cash_flow_eur'].sum(), 2)
        print(f"Cash at {broker}: {balance:,.2f} EUR (compare it with the cash balance the platform shows)")
        if balance < 0:
            issues.append(_issue(
                "Negative cash", broker, f"Cash {broker}", f"cash_{_platform_key(broker)}",
                f"The records add up to {balance:,.2f} EUR of cash, so the cash position is left out",
                "Cash records (e.g. deposits) are missing for this platform: check that every statement file was parsed"))
        elif balance > 0:
            positions.append({
                'ISIN': f"cash_{_platform_key(broker)}", 'Security Name': f"Cash {broker}",
                'Last Bought Date': rows['date'].max().strftime('%Y-%m-%d'), 'Current Quantity': balance,
                'Average Buy Price (EUR)': 1.0, 'Current Price (EUR)': 1.0, 'Native Currency': 'EUR',
                'Sector': 'Cash', 'Industry': 'Cash', 'Country': 'Cash', 'Unrealized PnL (EUR)': 0.0})
    return positions


def yearly_metrics(yearly):
    """'Dividends Collected in 2025 (EUR)', 'Interest Collected in ...', 'Total Taxes Withheld in ...'."""
    if not yearly:
        return pd.DataFrame(columns=['Performance Metric', 'Value'])
    df_y = pd.DataFrame(yearly, columns=['Metric', 'Year', 'Value'])
    order = {'Dividends Collected': 0, 'Interest Collected': 1, 'Total Taxes Withheld': 2}
    df_y = df_y.groupby(['Metric', 'Year'], as_index=False)['Value'].sum()
    df_y = df_y.sort_values(by=['Metric', 'Year'], key=lambda s: s.map(order) if s.name == 'Metric' else s)
    df_y['Performance Metric'] = df_y['Metric'] + ' in ' + df_y['Year'].astype(str) + ' (EUR)'
    return df_y[['Performance Metric', 'Value']]


# ==========================================
# ENGINE PIPELINE EXECUTION
# ==========================================
def run_pipeline():
    issues = []
    df_corr = load_corrections()
    df, corrections_applied = load_transactions(df_corr)
    df = normalise_records(df, issues)
    df = harmonise_isins(df, df_corr, corrections_applied)

    raw_active, closed_log, yearly, pnl_summary = match_fifo(df, issues)
    positions = consolidate_positions(raw_active)
    value_positions(positions, issues)

    for asset in positions:
        if str(asset['ISIN']).strip().lower() in UNKNOWN_ISINS:
            issues.append(_issue(
                "Unknown ISIN", asset['Platforms'], asset['Security Name'], asset['ISIN'],
                "The ISIN of this open position is unknown, so it is matched by name only",
                f"Add a row to config/portfolio_corrections.csv with security_name '{asset['Security Name']}' "
                "and correct_isin set to its ISIN (wrong_isin can stay empty)"))
    for _, corr in df_corr[~corrections_applied].iterrows():
        issues.append(_issue(
            "Correction not applied", corr['platform'], corr['security_name'], corr['wrong_isin'],
            f"No record matches this row of {CORRECTIONS_FILE.name} (wrong_isin '{corr['wrong_isin']}', "
            f"security_name '{corr['security_name']}', correct_isin '{corr['correct_isin']}')",
            "Check wrong_isin, security_name and platform against the input files; correct_isin is needed too"))

    df_active_out = pd.DataFrame(positions + cash_positions(df, issues), columns=POSITION_COLUMNS)
    df_closed_out = pd.DataFrame(closed_log)

    pnl_summary['Unrealized PnL (EUR)'] = df_active_out['Unrealized PnL (EUR)'].sum() if not df_active_out.empty else 0.0
    pnl_summary['Net Realized PnL (EUR)'] = (pnl_summary['Realized Gains (EUR)']
                                             + pnl_summary['Realized Losses / Harvestable (EUR)'])
    df_base_summary = pd.DataFrame(list(pnl_summary.items()), columns=['Performance Metric', 'Value'])
    df_summary_out = pd.concat([df_base_summary, yearly_metrics(yearly)], ignore_index=True)

    for col in ['Current Quantity', 'Average Buy Price (EUR)', 'Current Price (EUR)', 'Unrealized PnL (EUR)']:
        df_active_out[col] = df_active_out[col].apply(truncate_4_decimals)
    df_active_out.to_csv(FILE_CSV_OUT, index=False)

    if not df_closed_out.empty:
        for col in ['Quantity Sold', 'Sell Price (EUR)', 'Average Buy Price (EUR)', 'Total Profit or Loss (EUR)']:
            df_closed_out[col] = df_closed_out[col].apply(truncate_4_decimals)
    df_summary_out['Value'] = df_summary_out['Value'].apply(truncate_4_decimals)

    with pd.ExcelWriter(FILE_XLSX_OUT, engine='openpyxl') as writer:
        df_summary_out.to_excel(writer, sheet_name='Performance Metrics', index=False)
        df_closed_out.to_excel(writer, sheet_name='Closed Positions Log', index=False)

    pd.DataFrame(issues, columns=ISSUE_COLUMNS).to_csv(FILE_ISSUES_OUT, index=False)
    print(f"Data issues: {len(issues)} - see {FILE_ISSUES_OUT.name} or the Data Issues tab of the dashboard"
          if issues else "Data issues: none")
    print("Pipeline completed execution successfully.")

if __name__ == "__main__":
    run_pipeline()
