"""Portfolio: the Master Dashboard of notebook 02, over the whole window."""
from src.app import pipeline, ui

ui.dashboard_page("Portfolio dashboard", pipeline.PORTFOLIO_DASHBOARD, pipeline.PORTFOLIO_STEPS,
                  pipeline.portfolio_inputs(), run_key="portfolio")
