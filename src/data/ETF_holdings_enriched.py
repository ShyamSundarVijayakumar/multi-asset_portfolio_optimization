import time
import requests
import yfinance as yf
import pandas as pd
from pathlib import Path
from datetime import datetime

from src.config import ETF_REMINDER_DAYS

def process_universal_etf(input_path, output_path, config, map_path = None):
    """
    Processes both CSV and Excel files, dynamically finds headers, 
    and standardizes the output format.
    """
    # 1. Load Manual Map safely
    manual_map = {}
    if map_path is not None and Path(map_path).exists():
        map_df = pd.read_csv(map_path, encoding='latin-1')
        map_df.columns = map_df.columns.str.lower().str.strip()
        for _, row in map_df.iterrows():
            name = str(row.get('component name', '')).strip()
            if name and name != 'nan':
                manual_map[name] = {
                    "Symbol": str(row.get('symbol', '')).strip(),
                    "ISIN": str(row.get('isin', '')).strip()
                }

    # 2. Read Input File & Dynamically Skip Top Text
    input_file = Path(input_path)
    
    if input_file.suffix in ['.xlsx', '.xls']:
        temp_df = pd.read_excel(input_path, header=None)
        # Find header based on ISIN column name
        header_idx = temp_df[temp_df.apply(lambda r: r.astype(str).str.strip().eq(config['col_isin']).any(), axis=1)].index
        
        if not header_idx.empty:
            df = pd.read_excel(input_path, header=header_idx[0])
        else:
            df = pd.read_excel(input_path)
    else:
        df = pd.read_csv(input_path, encoding='latin-1')

    # --- WEIGHT NORMALIZATION & FILTERING ---
    # 1. Strip '%' and convert to numeric so we can calculate sums
    df['temp_weight'] = df[config['col_weight']].astype(str).str.replace('%', '', regex=False)
    df['numeric_weight'] = pd.to_numeric(df['temp_weight'], errors='coerce')
    
    # 2. Filter: Drop the disclaimers and empty text by keeping only valid numbers
    df = df[df['numeric_weight'].notna()].copy()
    
    # 3. Detect Native Excel Decimal Conversion (The 0.1112 issue)
    # If the sum of the weight column is <= 2.0 (meaning total weight is ~1.0 / 100%),
    # Pandas read the underlying decimals. We must multiply by 100 to restore 11.12.
    if df['numeric_weight'].sum() <= 2.0:
        df['numeric_weight'] = df['numeric_weight'] * 100
        
    # 4. Clean up temporary column
    df = df.drop(columns=['temp_weight'])

    # 3. Process Data
    output_data = []
    today_date = datetime.now().strftime("%Y-%m-%d")
    
    print(f"Starting to process {len(df)} stocks from {input_file.name}...")
    
    for i, row in df.iterrows():
        comp_name = str(row.get(config['col_name'], '')).strip()
        file_isin = str(row.get(config['col_isin'], '')).strip()
        
        # Skip empty rows
        if not comp_name or comp_name == 'nan': continue

        print(f"[{i+1}/{len(df)}] Processing: {comp_name}...", end="", flush=True)

        # A. Check Manual Map
        manual = manual_map.get(comp_name, {})
        symbol = manual.get("Symbol")
        isin = manual.get("ISIN") or file_isin

        # B. Fallback to API: Search Yahoo by ISIN first (Highly Efficient)
        if not symbol and isin and isin != 'nan':
            try:
                url = f"https://query2.finance.yahoo.com/v1/finance/search?q={isin}"
                data = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=5).json()
                symbol = next((q['symbol'] for q in data.get("quotes", []) if q.get("quoteType") == "EQUITY"), None)
            except: pass
            
        # C. Fallback to API: Search Yahoo by Company Name
        if not symbol:
            try:
                url = f"https://query2.finance.yahoo.com/v1/finance/search?q={requests.utils.quote(comp_name)}"
                data = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=5).json()
                symbol = next((q['symbol'] for q in data.get("quotes", []) if q.get("quoteType") == "EQUITY"), None)
            except: pass

        # D. Fetch Sector/Industry using the Symbol
        info = yf.Ticker(symbol).info if symbol else {}

        # E. Extract the scaled weight
        val = row['numeric_weight']
        
        # rounds up to 4 decimal places to prevent Python floating point artifacts 
        # (e.g. 11.12000001)
        clean_weight_str = f"{round(val, 4):g}"

        # 4. Standardize Output Format
        out_row = {
            "Date": today_date,
            "Index Name": config['index_name'],
            "Index Ticker Symbol": config['index_ticker'],
            "Component Name": comp_name,
            "Weight %": clean_weight_str,
            "Symbol": symbol or "",
            "ISIN": isin or info.get("isin", ""),
            "Sector": info.get("sector") or "",
            "Industry": info.get("industry") or "",
            "Country": row.get(config['col_country']) or info.get("country") or ""
        }
        output_data.append(out_row)
        print(" Done.")
        time.sleep(0.5)

    # 5. Write Standardized Output
    out_df = pd.DataFrame(output_data)
    columns_order = ["Date", "Index Name", "Index Ticker Symbol", "Component Name", "Weight %", "Symbol", "ISIN", "Sector", "Industry", "Country"]
    out_df = out_df[columns_order]
    
    # Use utf-8-sig to prevent UnicodeEncodeError
    out_df.to_csv(output_path, index=False, encoding='utf-8-sig')
    print(f"\nSuccessfully saved standardized file to: {output_path}")


def _file_date(path):
    """When a file was last written; None if there is no such file."""
    if path is None or not Path(path).exists():
        return None
    return datetime.fromtimestamp(Path(path).stat().st_mtime)


def etf_update_status(registry):
    """
    One row per ETF of the registry ({key: {'config', 'input', 'output', 'map'}}): its holdings file and that
    file's date, the last update (date of its enriched file), whether it needs an update, and whether the
    holdings file is older than ETF_REMINDER_DAYS. An ETF needs an update when its holdings file, or its
    manual map, is newer than its enriched file, or when it has no enriched file yet.
    """
    now = datetime.now()
    rows = []
    for key, data in registry.items():
        holdings, manual_map, updated = (_file_date(data[k]) for k in ('input', 'map', 'output'))
        if holdings is None:
            status, needs_update = "Holdings file not found", False
        elif updated is None:
            status, needs_update = "Not updated yet", True
        elif holdings > updated:
            status, needs_update = "New holdings file", True
        elif manual_map is not None and manual_map > updated:
            status, needs_update = "Manual map changed", True
        else:
            status, needs_update = "Up to date", False
        rows.append({
            "ETF": key,
            "Name": data['config']['index_name'],
            "Holdings file": Path(data['input']).name,
            "Holdings file date": holdings.date() if holdings else None,
            "Last update": updated.date() if updated else None,
            "Needs update": needs_update,
            "Download new file": holdings is not None and (now - holdings).days > ETF_REMINDER_DAYS,
            "Status": status,
        })
    return pd.DataFrame(rows)


def update_etfs(registry, update_all=False):
    """
    Updates the enriched file of every ETF that needs it (see etf_update_status), or of every ETF with
    update_all=True. An ETF whose holdings file is missing, or whose update fails (for example, no connection
    to Yahoo Finance), keeps its last enriched file.
    """
    status = etf_update_status(registry)
    for (key, data), row in zip(registry.items(), status.to_dict('records')):
        label = f"ETF {key} ({row['Name']})"
        reminder = f"; holdings file older than {ETF_REMINDER_DAYS} days, download a new one"
        print(f"{label}: {row['Status']}{reminder if row['Download new file'] else ''}")
        if row['Holdings file date'] is None or not (update_all or row['Needs update']):
            continue
        print(f"\n--- Updating {label} ---")
        try:
            process_universal_etf(input_path=data['input'], output_path=data['output'],
                                  map_path=data['map'], config=data['config'])
        except Exception as error:
            print(f"\n{label}: update failed ({type(error).__name__}: {error}); its last enriched file is kept.")
