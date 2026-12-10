import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import gc
from datetime import datetime
from pathlib import Path
from src.analytics import dashboard_theme as theme
from src.config import FILES
import logging
import faulthandler
faulthandler.enable()

logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')

# ==========================================
# 1. DATA PROCESSING & MATH ENGINE
# ==========================================

def clean_data(df):
    """Safely handles missing gaps (NaNs) via forward-filling and forces numeric types."""
    df = df.ffill()
    df = df.apply(pd.to_numeric, errors='coerce')
    df = df.replace([np.inf, -np.inf], np.nan).fillna(0)
    return df

def infer_trading_days(returns_col, asset_label=""):
    """Dynamically detects if a specific asset trades 252 days or 365 days."""
    try:
        returns_col = returns_col.dropna()
        n = len(returns_col)

        if n < 20:
            return 252

        start = returns_col.index.min()
        end = returns_col.index.max()
        days_span = (end - start).days

        if days_span == 0:
            return 252

        obs_per_year = n / (days_span / 365.25)
        result = 365 if obs_per_year > 300 else 252
        return result
    except Exception as e:
        print(f"[infer_trading_days] asset={asset_label} ERROR: {e} returning 247")
        return 252

def _calculate_metrics_core(items_iterator, aligned_df, risk_free_rate=0.0):
    """
    Calculates summary metrics independently per asset, and covariance/correlation 
    matrices utilizing dynamically tracked trading day frequencies.
    """
    summary_records = []
    # ==========================================
    # 1. CALCULATE SUMMARY METRICS INDEPENDENTLY
    # ==========================================
    for asset_name, series in items_iterator:
        clean_series = series.dropna().astype(float)
        
        if len(clean_series) < 2:
            continue
            
        days_in_year = infer_trading_days(clean_series, asset_label=asset_name)
        years_of_data = len(clean_series) / days_in_year if days_in_year else 0
        
        if years_of_data > 0:
            safe_series = clean_series.clip(lower=-0.999) 
            total_log_return = np.log1p(safe_series).sum()
            ann_return = float(np.expm1(total_log_return / years_of_data))
        else:
            ann_return = 0.0
            
        daily_vol = float(clean_series.std())
        ann_volatility = daily_vol * np.sqrt(days_in_year)
        
        if ann_volatility > 0.001:
            sharpe_ratio = float((ann_return - risk_free_rate) / ann_volatility)
        else:
            sharpe_ratio = 0.0  
            
        summary_records.append({
            'Asset': asset_name,
            'Annualized Return': ann_return,
            'Annualized Volatility': ann_volatility,
            'Sharpe Ratio': sharpe_ratio
        })
        
    summary_df = pd.DataFrame(summary_records)
    
    # ==========================================
    # 2. CALCULATE MATRICES USING ALIGNED DATA
    # ==========================================
    n_obs = len(aligned_df)
    n_cols = len(aligned_df.columns)
    
    # Safeguard: Prevent kernel crash from massive matrices
    if n_cols > 5000:
        print(f"Warning: Attempting to calculate covariance on {n_cols} columns. This requires massive memory. Skipping matrix computation.")
        cov_matrix = pd.DataFrame()
        corr_matrix = pd.DataFrame()
        return cov_matrix, corr_matrix, summary_df

    if n_obs > 1:
        cov_matrix = aligned_df.cov() * 252 
        corr_matrix = aligned_df.corr()
    else:
        columns = [rec['Asset'] for rec in summary_records]
        cov_matrix = pd.DataFrame(0.0, index=columns, columns=columns)
        corr_matrix = pd.DataFrame(1.0, index=columns, columns=columns)
        
    return cov_matrix, corr_matrix, summary_df

def compile_macro_metrics(data_input, risk_free_rate=0.0):
    if isinstance(data_input, pd.DataFrame):
        df_safe = data_input.loc[~data_input.index.duplicated(keep='last')].copy()
        
        for col in df_safe.columns:
            df_safe[col] = pd.to_numeric(df_safe[col], errors='coerce')
        
        aligned_df = df_safe.dropna()
        items_iterator = ((str(col), aligned_df[col]) for col in aligned_df.columns)

    return _calculate_metrics_core(items_iterator, aligned_df, risk_free_rate=risk_free_rate)
    
def compute_portfolio_weights(positions_path, mapper_path):
    try:
        pos_df = pd.read_csv(positions_path)
        map_df = pd.read_csv(mapper_path)
        
        pos_df.columns = [c.strip().lower() for c in pos_df.columns]
        map_df.columns = [c.strip().lower() for c in map_df.columns]
        
        merged = pd.merge(pos_df, map_df, on='isin', how='left')
        merged['total_value'] = merged['current quantity'] * merged['current price (eur)']
        total_portfolio_value = merged['total_value'].sum()
        
        weights_dict = {}
        for _, row in merged.iterrows():
            weight = row['total_value'] / total_portfolio_value if total_portfolio_value > 0 else 0
            ticker = str(row.get('yfinance_tickters', '')).strip()
            isin = str(row.get('isin', '')).strip().lower()
            
            if pd.notna(ticker) and ticker not in ['', 'nan']:
                weights_dict[ticker] = weights_dict.get(ticker, 0) + weight
            elif 'bonds' in isin or isin.startswith('cash'):
                # bonds entered by hand and uninvested broker cash share the cash series (FILES['bond'])
                weights_dict['bonds'] = weights_dict.get('bonds', 0) + weight
            elif 'real_estate' in isin or 'real estate' in isin:
                weights_dict['real_estate'] = weights_dict.get('real_estate', 0) + weight
                
        return weights_dict
    except Exception as e:
        logging.error(f"Failed to compute weights from files: {e}")
        return {}


# ==========================================
# 2. DASHBOARD UI ENGINE
# ==========================================

def get_vol_highlight(val):
    """Returns HTML annotation highlighting the standard deviation risk bracket."""
    if val < 0.10: return f"{val:.2%} (🟢 Low Risk)"
    elif val <= 0.20: return f"{val:.2%} (🟡 Moderate Risk)"
    elif val <= 0.30: return f"{val:.2%} (🟠 High Risk)"
    else: return f"{val:.2%} (🔴 Very High Risk)"

def get_sharpe_highlight(val):
    """Returns HTML annotation highlighting the risk-adjusted return bracket."""
    if val < 1.0: return f"{val:.2f} (Sub-par / Needs adjustment)"
    elif val < 2.0: return f"<b>{val:.2f} (🟢 Good / Balanced)</b>"
    elif val < 3.0: return f"<b>{val:.2f} (🔵 Very Good / Efficient)</b>"
    else: return f"<b>{val:.2f} (⭐ Excellent / Exceptional)</b>"

def create_html_table(df):
    """Metrics table: percentages, and risk ratings with their scale on hover."""
    df_styled = df.copy()
    df_styled['Annualized Return'] = df_styled['Annualized Return'].apply(lambda x: f"{x:.2%}")

    df_styled['Annualized Volatility'] = df_styled['Annualized Volatility'].apply(
        lambda x: f'<span title="Measures dispersion around the mean (historical volatility brackets:\n<10% Low Risk\n10-20% Moderate\n20-30% High\n>30% Very High)">{get_vol_highlight(x)}</span>'
    )
    df_styled['Sharpe Ratio'] = df_styled['Sharpe Ratio'].apply(
        lambda x: f'<span title="Excess return per unit of volatility relative to a risk-free rate.\nInterpretation Scale:\n<1.0: Sub-par / Weak return-to-risk\n1.0-1.99: Good / Balanced\n2.0-2.99: Very Good / Highly efficient\n>=3.0: Excellent / Outstanding">{get_sharpe_highlight(x)}</span>'
    )
    return theme.table_card("Annualized metrics", theme.datatable(df_styled, escape=False))


def get_plotly_divs(corr_matrix, summary_df, returns_df, matrix_css):
    """The three chart cards of a tab: correlation matrix, risk vs. return, daily return distribution."""
    n_assets = len(corr_matrix.columns)
    show_text = n_assets <= 15          # values and names on the marks only while they stay readable
    wide_matrix = matrix_css == "full-width"
    matrix_height = max(620 if wide_matrix else 500, n_assets * 28)

    fig_corr = px.imshow(
        corr_matrix.round(2), text_auto='.2f' if show_text else False,
        color_continuous_scale=theme.DIVERGING, zmin=-1, zmax=1, aspect='auto'
    )
    fig_corr.update_traces(xgap=2, ygap=2,
                           hovertemplate="<b>%{x}</b> × <b>%{y}</b><br>Correlation: %{z:.2f}<extra></extra>")
    fig_corr.update_layout(
        xaxis=dict(tickmode='linear', dtick=1, tickfont=dict(size=11), showline=False, showgrid=False, title=None),
        yaxis=dict(tickmode='linear', dtick=1, tickfont=dict(size=11), showgrid=False, title=None, autorange='reversed'),
        coloraxis_colorbar=dict(len=0.8, title=dict(text="Correlation", side="right")),
        margin=dict(l=8, r=8, t=8, b=8)
    )
    corr_card = theme.chart_card(theme.style_figure(fig_corr, matrix_height), "Correlation matrix", wide=wide_matrix,
                                 note="Blue: assets move in opposite directions, red: together, grey: unrelated.")

    fig_scatter = px.scatter(
        summary_df, x='Annualized Volatility', y='Annualized Return',
        text='Asset' if show_text else None, color='Sharpe Ratio', hover_name='Asset',
        color_continuous_scale=theme.SEQUENTIAL[1:]          # the lightest step would vanish on the surface
    )
    fig_scatter.update_traces(
        marker=dict(size=11, line=dict(width=2, color=theme.INK['light']['surface'])), textposition='top center',
        cliponaxis=False,
        hovertemplate=("<b>%{hovertext}</b><br>Return %{y:.2%} · Volatility %{x:.2%}<br>"
                       "Sharpe %{marker.color:.2f}<extra></extra>"))

    def padded(values):          # axis range with room for the point labels
        low, high = float(np.nanmin(values)), float(np.nanmax(values))
        pad = 0.1 * (high - low) if high > low else max(0.01, 0.1 * abs(high))
        return [low - pad, high + pad]

    fig_scatter.update_layout(
        xaxis=dict(tickformat=".1%", title="Annualized volatility", showgrid=True,
                   range=padded(summary_df['Annualized Volatility'])),
        yaxis=dict(tickformat=".1%", title="Annualized return", range=padded(summary_df['Annualized Return'])),
        coloraxis_colorbar=dict(title=dict(text="Sharpe", side="right")))
    scatter_card = theme.chart_card(theme.style_figure(fig_scatter, 500), "Risk vs. return", wide=False,
                                    note="Colour: Sharpe ratio, the return per unit of risk (scale on the right).")

    flat_returns = returns_df.values.flatten()
    flat_returns = flat_returns[~np.isnan(flat_returns)]

    fig_dist = go.Figure(go.Histogram(
        x=flat_returns, nbinsx=100, marker_color=theme.SERIES[0],
        hovertemplate="Daily return %{x}<br>Days: %{y}<extra></extra>"))
    fig_dist.update_layout(bargap=0.08, showlegend=False,
                           xaxis=dict(tickformat=".1%", title="Daily return"), yaxis=dict(title="Frequency"))
    dist_card = theme.chart_card(theme.style_figure(fig_dist, 500), "Daily return distribution", wide=False,
                                 note="All daily returns of the tab's assets, pooled.")

    return corr_card, scatter_card, dist_card


def build_master_dashboard(tabs_data, kpi_data, out_path: Path):
    """Writes the risk dashboard: KPI cards for the whole portfolio and one tab per asset class."""
    tabs = [(tab_id, content['corr'] + content['scatter'] + content['dist'] + content['table'])
            for tab_id, content in tabs_data.items()]
    kpis = [
        {'label': 'Portfolio volatility', 'value': f"{kpi_data['vol']:.2%}",
         'hint': "Measures the dispersion of portfolio returns around the mean (historical volatility brackets:\n"
                 "<10% Low Risk\n10-20% Moderate\n20-30% High\n>30% Very High)"},
        {'label': 'Sharpe ratio', 'value': f"{kpi_data['sharpe']:.2f}",
         'hint': "Excess return per unit of volatility relative to a risk-free rate.\nInterpretation Scale:\n"
                 "<1.0: Sub-par / Weak return-to-risk\n1.0-1.99: Good / Balanced\n2.0-2.99: Very Good / Highly efficient\n"
                 ">=3.0: Excellent / Outstanding"},
        {'label': 'Max drawdown', 'value': f"{kpi_data['mdd']:.2%}", 'hint': "Worst historical peak-to-trough drop"},
        {'label': 'Daily VaR (95%)', 'value': f"{kpi_data['var']:.2%}",
         'hint': "Maximum expected daily loss (95% confidence)"},
    ]
    subtitle = (f"Updated {datetime.now():%Y-%m-%d %H:%M} · today's portfolio weights applied to past returns · "
                "risk-free rate 0%")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(theme.render_page("Portfolio Risk Analytics", kpis, tabs, subtitle=subtitle))


# ==========================================
# 3. MAIN EXECUTION PIPELINE
# ==========================================

def run_portfolio_analytics(processed_dir: Path, chart_dir: Path, positions_csv: Path, mapper_csv: Path):
    target_dir = Path(processed_dir) / "Asset class"
    
    export_dir = Path(chart_dir) / "data_exports"
    export_dir.mkdir(parents=True, exist_ok=True)
    
    dashboard_tabs = {}
    
    weights_dict = compute_portfolio_weights(positions_csv, mapper_csv)
    all_individual_returns = pd.DataFrame()

    # 1. MICRO ANALYSIS (Intra-Asset Class)
    for file_path in target_dir.glob("*_Consolidated.csv"):
        class_name = file_path.stem.replace("_Consolidated", "").replace("_", " ")
        
        df = pd.read_csv(file_path, index_col=0, parse_dates=True)
        df.index = pd.to_datetime(df.index).tz_localize(None).normalize()
        df = clean_data(df)
        
        returns = df.pct_change().dropna(how='all')
        all_individual_returns = pd.concat([all_individual_returns, returns], axis=1)
        
        if len(returns) < 2 or len(returns.columns) < 2:
            continue
            
        try:
            cov, corr, summary = compile_macro_metrics(returns, risk_free_rate=0.0)
            
            safe_name = class_name.replace(" ", "_")
            summary.to_csv(export_dir / f"IntraClass_{safe_name}_Metrics.csv", index=False)
            cov.to_csv(export_dir / f"IntraClass_{safe_name}_Covariance.csv")
            
            n_assets = len(corr.columns)
            matrix_css = "full-width" if n_assets >= 12 else "half-width"
            scatter_css = "half-width"
            
            corr_div, scatter_div, dist_div = get_plotly_divs(corr, summary, returns, matrix_css)
            table_html = create_html_table(summary)
            
            dashboard_tabs[class_name] = {
                'corr': corr_div, 'scatter': scatter_div, 'dist': dist_div, 
                'table': table_html, 'matrix_css': matrix_css, 'scatter_css': scatter_css
            }
        except Exception as ex:
            logging.error(f"[{class_name}] ERROR: {ex}")

    # 2. MACRO ANALYSIS
    macro_returns_dict = {}

    for file_path in target_dir.glob("*_EW_Index.csv"):
        df = pd.read_csv(file_path, index_col=0, parse_dates=True)
        df.index = pd.to_datetime(df.index).tz_localize(None).normalize()
        class_name = file_path.stem.replace("_EW_Index", "").replace("_", " ")
        ret = df['Index_Value'].pct_change()
        macro_returns_dict[class_name] = pd.to_numeric(ret, errors='coerce')

    # single-series asset classes: the cash series (bond class) and real estate, named as in src/config.py
    standalone = {'Cash & Bonds': FILES['bond'].name, 'Real Estate': FILES['real_estate'].name}
    for name, filename in standalone.items():
        file_path = target_dir / filename
        if file_path.exists():
            df = pd.read_csv(file_path, index_col=0)
            df.index = pd.to_datetime(df.index, dayfirst=True, format='mixed').tz_localize(None).normalize()
            ret = pd.to_numeric(df['Daily_Return_EUR'], errors='coerce')
            macro_returns_dict[name] = ret
            key = 'bonds' if name == 'Cash & Bonds' else 'real_estate'
            all_individual_returns[key] = ret

    # 3. TRUE PORTFOLIO METRICS
    kpi_data = {'vol': 0.0, 'sharpe': 0.0, 'mdd': 0.0, 'var': 0.0}
    
    if weights_dict and not all_individual_returns.empty:
        all_individual_returns = clean_data(all_individual_returns)
        true_portfolio_returns = pd.Series(0.0, index=all_individual_returns.index)
        
        for ticker, weight in weights_dict.items():
            if ticker in all_individual_returns.columns:
                true_portfolio_returns += all_individual_returns[ticker] * weight
                
        port_days = infer_trading_days(true_portfolio_returns)
        safe_series = true_portfolio_returns.clip(lower=-0.999)
        total_log_return = np.log1p(safe_series).sum()
        years = len(true_portfolio_returns.dropna()) / port_days
        ann_return = float(np.expm1(total_log_return / years))
        kpi_data['vol'] = true_portfolio_returns.std() * np.sqrt(port_days)
        
        kpi_data['sharpe'] = (ann_return - 0) / kpi_data['vol'] if kpi_data['vol'] > 0 else 0
        
        kpi_data['var'] = np.percentile(true_portfolio_returns.dropna(), 5)
        non_na = true_portfolio_returns.dropna()
        cumulative_returns = (1 + true_portfolio_returns).cumprod()
        peak = cumulative_returns.cummax()
        drawdown = (cumulative_returns - peak) / peak
        kpi_data['mdd'] = drawdown.min()     

    # 4. COMPILE MACRO TABS
    if macro_returns_dict:
        series_dict = {}
        
        for asset_name, s in macro_returns_dict.items():
            # Standardize and deduplicate dates
            s = s.loc[~s.index.duplicated(keep='last')]
            series_dict[asset_name] = pd.to_numeric(s, errors='coerce')
        
        aligned_df = pd.concat(series_dict, axis=1, join='inner').dropna()
        try:
            cov, corr, summary = _calculate_metrics_core(series_dict.items(), aligned_df, risk_free_rate=0.0)
            summary.to_csv(export_dir / "Macro_Allocation_Metrics.csv", index=False)
            cov.to_csv(export_dir / "Macro_Allocation_Covariance.csv")
            
            n_assets = len(corr.columns)
            matrix_css = "full-width" if n_assets >= 12 else "half-width"
            
            corr_div, scatter_div, dist_div = get_plotly_divs(corr, summary, aligned_df, matrix_css)
            table_html = create_html_table(summary)
            
            dashboard_tabs = {"Macro Allocation": {
                'corr': corr_div, 'scatter': scatter_div, 'dist': dist_div,
                'table': table_html, 'matrix_css': matrix_css, 'scatter_css': 'half-width'
            }} | dashboard_tabs
        except Exception as ex:
            logging.error(f"[MACRO] ERROR: {ex}")
    
    if dashboard_tabs:
        build_master_dashboard(dashboard_tabs, kpi_data, Path(chart_dir) / "Master_Risk_Dashboard.html")
        gc.collect()