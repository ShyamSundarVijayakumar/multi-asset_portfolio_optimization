"""Broker statement parsers, one module per source. Each turns its source's PDFs or CSV exports into
records with the same columns (buys, sells, dividends; for source C also interest and cash movements)
with amounts in EUR."""
from .source_a import clean_decimal, extract_data_from_searchable_pdf
from .source_b import check_source_b, extract_source_b, source_b_kind
from .source_c import extract_source_c_csv
from .source_d import extract_source_d_csv

__all__ = ["clean_decimal", "extract_data_from_searchable_pdf",            # source A
           "check_source_b", "extract_source_b", "source_b_kind",          # source B
           "extract_source_c_csv", "extract_source_d_csv"]                 # sources C and D
