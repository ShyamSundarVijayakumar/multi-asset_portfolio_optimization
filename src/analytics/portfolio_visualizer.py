"""
Master Dashboard
----------------
Builds Master_Dashboard.html from the consolidated positions, the PnL & tax summary, the
look-through exposure and the data issues: a look-through treemap, asset class allocation and
performance, equity sectors, countries, PnL drivers, realized PnL and income by year, and
sortable tables. The page layout and colours come from dashboard_theme.py.
"""
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from pathlib import Path

from src.analytics import dashboard_theme as theme

# asset classes in a fixed order, so each class keeps its colour from run to run (commodities follow)
CLASS_ORDER = ["Equity (Stock)", "ETF", "Cash", "Bonds", "Cryptocurrency", "Real Estate"]


def determine_asset_class(row, etf_vars):
    """Classifies assets dynamically using custom rules."""
    isin = str(row.get('ISIN', '')).upper().strip()
    name = str(row.get('Security Name', '')).strip()
    name_lower = name.lower()
    sector = str(row.get('Sector', '')).strip().lower()

    if any(x and (name == x or isin == str(x).upper().strip()) for x in etf_vars):
        return "ETF"
    elif sector == "cash" or isin.startswith("CASH"):
        return "Cash"
    elif "BOND" in isin or "bond" in name_lower:
        return "Bonds"
    elif isin.startswith("CRYPTO CURRENCY") or sector == "cryptocurrency":
        return "Cryptocurrency"
    elif sector == "real estate":
        return "Real Estate"
    elif sector == "commodities" or "gold" in name_lower or "silver" in name_lower or isin in ["GC=F", "SI=F"]:
        return f"Commodity ({name})"
    else:
        return "Equity (Stock)"

def create_html_table(df, drop_cols=None):
    """Sortable table of df (numbers rounded to 2 decimals, gaps shown as N/A), rows in df's order."""
    if drop_cols:
        df = df.drop(columns=[c for c in drop_cols if c in df.columns], errors='ignore')
    return theme.datatable(df.round(2).fillna("N/A"))


def _donut(labels, values, colors, height=520):
    """Donut with the shares outside and a legend naming every slice; slices in the given order,
    separated by 2px gaps in the surface colour."""
    total = float(sum(values)) or 1.0
    shares = [f"{v / total:.1%}" if v / total >= 0.02 else "" for v in values]   # tiny slices: legend + hover
    fig = go.Figure(go.Pie(
        labels=labels, values=values, hole=0.6, sort=False, direction='clockwise',
        marker=dict(colors=colors, line=dict(color=theme.INK['light']['surface'], width=2)),
        text=shares, textinfo='text', textposition='outside', automargin=True,
        hovertemplate="<b>%{label}</b><br>€%{value:,.0f} · %{percent}<extra></extra>"))
    fig.update_layout(showlegend=True, legend=dict(orientation='v', x=1.02, y=0.5, yanchor='middle', xanchor='left'),
                      margin=dict(l=24, r=24, t=40, b=40))
    return theme.style_figure(fig, height)


def generate_master_dashboard(file_positions, file_summary, file_look_through, etf_vars, chart_dir):
    print("Compiling Master Interactive Dashboard...")

    df_pos = pd.read_csv(file_positions)
    df_look = pd.read_csv(file_look_through)

    val_col = 'Total Value (EUR)'
    df_pos['Total Value (EUR)'] = df_pos['Current Quantity'] * df_pos['Current Price (EUR)']
    df_pos['Asset Class'] = df_pos.apply(lambda row: determine_asset_class(row, etf_vars), axis=1)

    df_pos['Invested Amount (EUR)'] = df_pos['Current Quantity'] * df_pos['Average Buy Price (EUR)']
    inv_col = 'Invested Amount (EUR)'

    charts = []          # (tab label, card html)

    # --- 1. TREEMAP (look-through exposure) ---
    plot_df = df_look.copy()
    plot_df = plot_df[plot_df[val_col].notna() & (plot_df[val_col] > 0)].copy()
    plot_df[val_col] = plot_df[val_col].round(1)

    columns_to_clean = ['Sector', 'Industry', 'Group Key', 'Security Name']
    for col in columns_to_clean:
        if col in plot_df.columns:
            plot_df[col] = plot_df[col].fillna(f"Unknown {col}").astype(str).str.strip()
            plot_df.loc[plot_df[col] == "", col] = f"Unknown {col}"

    if not plot_df.empty:
        sectors = plot_df.groupby('Sector')[val_col].sum().sort_values(ascending=False).index
        fig_tree = px.treemap(
            plot_df,
            path=[px.Constant("Total Portfolio"), 'Sector', 'Industry', 'Security Name'],
            values=val_col,
            color='Sector',
            color_discrete_map={'(?)': theme.INK['light']['page'], **theme.category_colors(sectors)},
            hover_data=['Group Key', 'Source'] if 'Group Key' in plot_df.columns else None
        )
        fig_tree.update_traces(
            texttemplate="<b>%{label}</b><br>€%{value:,.0f}<br>%{percentParent:.1%}",
            hovertemplate="<b>%{label}</b><br>Value: €%{value:,.1f}<br>Share: %{percentParent:.2%}<extra></extra>",
            marker=dict(line=dict(color=theme.INK['light']['surface'], width=2)),
            root_color=theme.INK['light']['page'], pathbar=dict(thickness=24)
        )
        fig_tree.update_layout(margin=dict(t=8, l=8, r=8, b=8))
        charts.append(("Exposure Treemap", theme.chart_card(
            theme.style_figure(fig_tree, 620), "Portfolio look-through exposure",
            note="ETFs are split into their holdings. Click a sector or industry to zoom in.")))
    else:
        print("Warning: Look-through data is empty after filtering positive values.")

    # --- 2. ASSET CLASS (donut) ---
    df_asset_class = df_pos.groupby('Asset Class')['Total Value (EUR)'].sum()
    order = [c for c in CLASS_ORDER if c in df_asset_class.index]
    order += sorted(c for c in df_asset_class.index if c not in order)
    class_colors = theme.category_colors(order)
    fig_asset = _donut(order, df_asset_class.reindex(order).values, [class_colors[c] for c in order])
    charts.append(("Asset Classes", theme.chart_card(fig_asset, "Asset class allocation")))

    # --- 3. ASSET CLASS PERFORMANCE ---
    df_perf = df_pos.groupby('Asset Class')[[inv_col, 'Total Value (EUR)']].sum().reindex(order)
    # Invested amount can be 0 (e.g. shares received for free) -> avoid inf %
    invested = df_perf[inv_col].where(df_perf[inv_col] != 0)
    change = ((df_perf['Total Value (EUR)'] - invested) / invested * 100).map(
        lambda x: "N/A" if pd.isna(x) else f"{x:+.2f}%")
    fmt = theme.money_format(df_perf.values.ravel())
    fig_perf = go.Figure([
        go.Bar(name='Invested amount', x=order, y=df_perf[inv_col], marker_color=theme.NEUTRAL,
               customdata=change, hovertemplate=f"Invested: €%{{y:{fmt}}}<extra></extra>"),
        go.Bar(name='Present value', x=order, y=df_perf['Total Value (EUR)'], marker_color=theme.SERIES[0],
               customdata=change, text=theme.money_text(df_perf['Total Value (EUR)'], fmt), textposition='outside', constraintext='none',
               cliponaxis=False, hovertemplate=f"Present value: €%{{y:{fmt}}}<br>Change: %{{customdata}}<extra></extra>"),
    ])
    fig_perf.update_layout(barmode='group', hovermode='x unified', yaxis_title='EUR',
                           bargap=theme.bar_gap(len(order), 2), bargroupgap=0.12)
    charts.append(("Class Performance", theme.chart_card(
        theme.style_figure(fig_perf, 500), "Invested amount vs present value by asset class",
        note="Grey: amount invested in the open positions, blue: their value today.")))

    # --- 4. SECTOR-WISE ALLOCATION FOR STOCKS ---
    df_stocks = df_pos[df_pos['Asset Class'] == 'Equity (Stock)'].copy()
    if 'Sector' in df_stocks.columns and not df_stocks.empty:
        df_stock_sector = df_stocks.groupby('Sector')['Total Value (EUR)'].sum().sort_values(ascending=False)
        sector_colors = theme.category_colors(df_stock_sector.index)
        fig_stock_sector = _donut(list(df_stock_sector.index), df_stock_sector.values,
                                  [sector_colors[s] for s in df_stock_sector.index])
        charts.append(("Equity Sectors", theme.chart_card(
            fig_stock_sector, "Sector allocation (equities only)",
            note="The eight largest sectors have their own colour; smaller sectors are grey.")))

    # --- 5. COUNTRY ALLOCATION (look-through based) ---
    if 'Country' in df_look.columns:
        df_country = df_look.groupby('Country')[val_col].sum().reset_index().sort_values(by=val_col)
        fig_country = go.Figure(go.Bar(
            x=df_country[val_col], y=df_country['Country'], orientation='h', marker_color=theme.SERIES[0],
            hovertemplate="<b>%{y}</b><br>€%{x:,.0f}<extra></extra>"))
        fig_country.update_layout(xaxis_title='EUR', bargap=0.35, xaxis=dict(showgrid=True, showline=False),
                                  yaxis=dict(showgrid=False, showline=True))
        charts.append(("Countries", theme.chart_card(
            theme.style_figure(fig_country, min(900, max(320, 34 * len(df_country) + 110))),
            "Geographic capital allocation (underlying holdings)")))
    else:
        print("Note: 'Country' column not found in look-through data; skipping Geographic chart.")

    # --- 6. WATERFALL PNL ---
    df_metrics = pd.DataFrame()
    if Path(file_summary).exists():
        try:
            df_metrics = pd.read_excel(file_summary, sheet_name='Performance Metrics')
            metric = dict(zip(df_metrics['Performance Metric'], df_metrics['Value']))
            gains = metric['Realized Gains (EUR)']
            losses = metric['Realized Losses / Harvestable (EUR)']
            unrealized = metric['Unrealized PnL (EUR)']
            fees = metric['Total Broker Fees Paid (EUR)']
            steps = [gains, losses, unrealized, -fees]
            names = ["Realized gains", "Realized losses", "Unrealized PnL", "Broker fees paid", "Net portfolio PnL"]
            amounts = theme.money_text(steps + [sum(steps)])

            fig_pnl = go.Figure(go.Waterfall(
                name="PnL", orientation="v", measure=["relative", "relative", "relative", "relative", "total"],
                # each amount sits under its bar, in the axis label, so small bars never collide with it
                x=[f"{n}<br><b>{a}</b>" for n, a in zip(names, amounts)], y=steps + [0],
                hovertemplate="%{x}<extra></extra>",
                connector={"line": {"color": theme.INK['light']['axis'], "width": 1}},
                increasing={"marker": {"color": theme.GAIN}}, decreasing={"marker": {"color": theme.LOSS}},
                totals={"marker": {"color": theme.NEUTRAL}}
            ))
            fig_pnl.update_layout(showlegend=False, yaxis_title='EUR', waterfallgap=theme.bar_gap(5, bar_px=56))
            charts.append(("PnL Drivers", theme.chart_card(
                theme.style_figure(fig_pnl, 500), "Portfolio capital value drivers",
                note="Blue raises the PnL, red lowers it; the grey bar is the net result.")))
        except Exception as e:
            print(f"Metrics notation skip: {e}")

    # --- 7. YEARLY PNL SUMMARY ---
    try:
        df_closed = pd.read_excel(file_summary, sheet_name='Closed Positions Log')
        df_closed['Sell Date'] = pd.to_datetime(df_closed['Sell Date'])
        df_closed['Year'] = df_closed['Sell Date'].dt.year
        df_yearly = df_closed.groupby('Year')['Total Profit or Loss (EUR)'].sum().reset_index()
        df_yearly['Year_Str'] = df_yearly['Year'].astype(str)
        pnl = df_yearly['Total Profit or Loss (EUR)']
        labels = theme.money_text(pnl)

        fig_yearly = go.Figure(go.Bar(
            x=df_yearly['Year_Str'], y=pnl, marker_color=[theme.GAIN if v >= 0 else theme.LOSS for v in pnl],
            text=labels, textposition='outside', constraintext='none', cliponaxis=False, customdata=labels,
            hovertemplate="<b>%{x}</b><br>%{customdata}<extra></extra>"))
        fig_yearly.update_layout(xaxis_title="Year", yaxis_title='EUR', bargap=theme.bar_gap(len(df_yearly)))
        fig_yearly.update_xaxes(type='category')
        charts.append(("Realized PnL by Year", theme.chart_card(
            theme.style_figure(fig_yearly, 500), "Realized profit/loss by year",
            note="Blue: net gain in the year, red: net loss.")))
    except Exception as e:
        print(f"Could not generate Yearly PnL chart: {e}")

    # --- 8. YEAR-OVER-YEAR DIVIDEND & INTEREST INCOME ---
    try:
        if 'Performance Metric' in df_metrics.columns and 'Value' in df_metrics.columns:
            # Rows like "Dividends Collected in 2025 (EUR)" and "Interest Collected in 2025 (EUR)"
            metric = df_metrics['Performance Metric'].astype(str)
            is_income = metric.str.contains('(?:Dividends|Interest) Collected in', na=False, case=False)
            df_income = df_metrics[is_income].copy()
            df_income['Income'] = metric.str.extract(r'^(Dividends|Interest)', expand=False)
            df_income['Year'] = df_income['Performance Metric'].str.extract(r'(\d{4})', expand=False)
            df_income['Value'] = pd.to_numeric(df_income['Value'], errors='coerce')
            df_income = df_income.dropna(subset=['Year', 'Value'])
            table = df_income.pivot_table(index='Year', columns='Income', values='Value', aggfunc='sum').sort_index()
            fmt = theme.money_format(table.fillna(0).values.ravel())

            kinds = [c for c in ['Dividends', 'Interest'] if c in table.columns]
            fig_div = go.Figure([
                go.Bar(name=income, x=table.index, y=table[income], marker_color=theme.SERIES[i],
                       hovertemplate=f"{income}: €%{{y:{fmt}}}<extra></extra>")
                for i, income in enumerate(kinds)])
            # one label per year, the total, above the taller bar (two labels per year would collide)
            totals = table[kinds].fillna(0).sum(axis=1)
            for i, (top, label) in enumerate(zip(table[kinds].max(axis=1), theme.money_text(totals, fmt))):
                # x is the category's position: a year such as '2024' would be read as position 2024
                fig_div.add_annotation(x=i, y=top, text=label, showarrow=False, yanchor='bottom', yshift=4)
            fig_div.update_layout(barmode='group', hovermode='x unified', xaxis_title='Year', yaxis_title='EUR',
                                  bargap=theme.bar_gap(len(table), len(kinds)), bargroupgap=0.12)
            fig_div.update_xaxes(type='category')
            charts.append(("Income", theme.chart_card(
                theme.style_figure(fig_div, 500), "Year-over-year dividend & interest income",
                note="Dividends after withholding tax, interest on uninvested broker cash; "
                     "the number above each year is its total income.")))
        else:
            print("Warning: 'Performance Metric' or 'Value' column missing in Dividend Log.")
    except Exception as e:
        print(f"Could not generate Dividend Tracking chart: {e}")

    # --- 9. NATIVE HTML DATA TABLES ---
    if 'Unrealized PnL (EUR)' in df_pos.columns:
        df_pos_sorted = df_pos.sort_values(by='Unrealized PnL (EUR)', ascending=False)
    else:
        df_pos_sorted = df_pos

    val_col_look = 'Total Value (EUR)'
    df_look_sorted = df_look.sort_values(by=val_col_look, ascending=False)

    tables = [
        ("Positions", theme.table_card("Positions", create_html_table(df_pos_sorted, drop_cols=['Native Currency', 'Asset Class']))),
        ("Look-Through", theme.table_card("Look-through exposure", create_html_table(df_look_sorted, drop_cols=['Source', 'Group Key']))),
    ]

    # --- 10. DATA ISSUES (written by the portfolio engine next to the positions file) ---
    file_issues = Path(file_positions).parent / "Data_Issues.csv"
    df_issues = pd.read_csv(file_issues) if file_issues.exists() else pd.DataFrame()
    if df_issues.empty:
        tables.append(("Data Issues", theme.message_card("Data issues", "No data issues found.")))
    else:
        tables.append(("Data Issues", theme.table_card(
            "Data issues", create_html_table(df_issues),
            note="Records that need attention, each with how to fix it (from the portfolio engine)."), len(df_issues)))

    # --- PAGE ---
    total_value = df_pos['Total Value (EUR)'].sum()
    unrealized_total = pd.to_numeric(df_pos['Unrealized PnL (EUR)'], errors='coerce').sum()
    metric = dict(zip(df_metrics.get('Performance Metric', []), df_metrics.get('Value', [])))
    kpis = [
        {'label': 'Total value', 'value': f"€{total_value:,.0f}"},
        {'label': 'Unrealized PnL', 'value': f"€{unrealized_total:,.0f}"},
        {'label': 'Net realized PnL', 'value': f"€{metric.get('Net Realized PnL (EUR)', 0):,.0f}",
         'hint': 'Realized gains plus realized losses of all closed positions'},
        {'label': 'Data issues', 'value': f"{len(df_issues)}", 'hint': 'See the Data Issues tab'},
    ]
    master_html = theme.render_page("Portfolio Analytics Dashboard", kpis, charts + tables)

    out_path = Path(chart_dir) / "Master_Dashboard.html"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(master_html)

    print(f"SUCCESS: Master Dashboard generated at {out_path}")
    return out_path
