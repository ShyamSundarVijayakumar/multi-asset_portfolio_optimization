"""Tests for the Source B parser: source_b_kind, extract_source_b and check_source_b.

The page texts are made up in the layout of the broker's documents and hold no real account data.
Run from the project root:  python tests/test_source_b_source_b.py   (pytest also finds these tests)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))   # project root, so 'src' imports as in the notebooks
from src.data.parsers import source_b

OLD_NAME = "2026-01-31-Contract-note-DE0000000001.pdf"
NEW_NAME = "AB12C34_2026-01-31 Contract note DE0000000001.pdf"
DIVIDEND_NAME = "2026-04-15-Corporate-actions-DE0000000002.pdf"
HEADER = ["Contract note", "for client order", "Execution 30.01.2026 12:44:18 Exchange ID 1234",
          "Type Security Quantity Price Amount"]
DIVIDEND_HEADER = ["Dividend", "Entitled security Sample Dividend AG",
                   "Booking Value date Type Amount / pcs. Entitled quantity Total amount"]


def parse(file_name, *lines):
    """Record and check problems for a page made of the given lines."""
    text = "\n".join(lines)
    record = source_b.extract_source_b(Path(file_name), text)
    return record, source_b.check_source_b(record, text)


def test_file_kinds_in_both_name_styles():
    assert source_b.source_b_kind(OLD_NAME) == "contract_note"
    assert source_b.source_b_kind(NEW_NAME) == "contract_note"
    assert source_b.source_b_kind(DIVIDEND_NAME) == "corporate_action"
    assert source_b.source_b_kind("AB12C34_2026-04-15 Corporate actions DE0000000002.pdf") == "corporate_action"
    assert source_b.source_b_kind("AB12C34_2026-01-31 Cost information DE0000000001.pdf") is None


def test_buy_without_fees():
    record, problems = parse(OLD_NAME, *HEADER, "Buy Sample Equity Fund (Acc) 20.00 pc. 101.25 EUR 2,025.00 EUR",
                             "DE0000000001", "Total 2,025.00 EUR")
    assert (record["type"], record["date"], record["isin"]) == ("buy", "2026-01-30", "DE0000000001")
    assert (record["quantity"], record["price"], record["broker_fee"]) == (20.0, 101.25, "0.00")
    assert record["security_name"] == "Sample_Equity_Fund_(Acc)"
    assert problems == []


def test_buy_with_fee_and_new_file_name():
    record, problems = parse(NEW_NAME, *HEADER, "Buy Small Cap Co 15.00 pc. 3.120 EUR 46.80 EUR",
                             "Order fees +0.99 EUR", "Debit 47.79 EUR")
    assert (record["type"], record["date"], record["broker_fee"]) == ("buy", "2026-01-30", "0.99")
    assert problems == []


def test_sell_is_not_a_dividend():
    # a sell's 'Credit' line is the sale proceeds; it used to turn the record into a dividend
    record, problems = parse(OLD_NAME, *HEADER, "Sell Sample Corp B 4.00 pc. 25.105 EUR 100.42 EUR",
                             "Order fees -0.99 EUR", "Credit 99.43 EUR")
    assert (record["type"], record["quantity"], record["price"]) == ("sell", 4.0, 25.105)
    assert record["dividend_after_taxes"] == "0.00"
    assert problems == []


def test_sell_with_taxes():
    record, problems = parse(OLD_NAME, *HEADER, "Sell Gain Corp 10.00 pc. 150.00 EUR 1,500.00 EUR",
                             "Order fees -0.99 EUR", "Taxes -26.38 EUR", "Credit 1,472.63 EUR")
    assert (record["type"], record["tax_withheld"], record["broker_fee"]) == ("sell", "26.38", "0.99")
    assert problems == []


def test_price_above_1000_fractional_quantity_and_name_with_digits():
    record, problems = parse(OLD_NAME, *HEADER, "Buy World 500 Index ETF (Acc) 0.523456 pc. 1,612.40 EUR 844.02 EUR",
                             "Order fees +0.99 EUR", "Debit 845.01 EUR")
    assert (record["quantity"], record["price"]) == (0.523456, 1612.4)
    assert record["security_name"] == "World_500_Index_ETF_(Acc)"
    assert problems == []


def test_dividend():
    record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, "15.04.202616.04.2026 Credit 0.25 EUR 5 1.25 EUR",
                             "Taxes -0.33 EUR", "Total 0.92 EUR")
    assert (record["type"], record["security_name"], record["date"]) == ("dividend", "Sample_Dividend_AG", "2026-04-16")
    assert (record["quantity"], record["price"]) == (5.0, 0.25)
    assert (record["tax_withheld"], record["dividend_after_taxes"]) == ("0.33", "0.92")
    assert problems == []


def test_dividend_with_spaced_dates_and_large_quantity():
    record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, "15.04.2026 16.04.2026 Credit 0.25 EUR 1,200 300.00 EUR",
                             "Taxes -79.13 EUR", "Total 220.87 EUR")
    assert (record["quantity"], record["price"], record["dividend_after_taxes"]) == (1200.0, 0.25, "220.87")
    assert problems == []


def test_dividend_in_foreign_currency_with_foreign_withholding_tax():
    # amount per share in DKK, gross amount in EUR: the price is stored in EUR (gross / quantity)
    record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, "Exchange rate",
                             "15.04.202616.04.2026 Credit 3.75 DKK 5 2.51 EUR", "DKK / EUR 7.4654",
                             "Foreign withholding tax -0.68 EUR", "Total 1.83 EUR")
    assert (record["type"], record["quantity"], record["price"], record["currency"]) == ("dividend", 5.0, 0.502, "EUR")
    assert (record["tax_withheld"], record["dividend_after_taxes"]) == ("0.68", "1.83")
    assert problems == []


def test_foreign_withholding_tax_and_german_taxes_are_added_up():
    record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, "15.04.202616.04.2026 Credit 0.52 USD 10 4.60 EUR",
                             "Foreign withholding tax -0.69 EUR", "Taxes -0.52 EUR", "Total 3.39 EUR")
    assert record["tax_withheld"] == "1.21"
    assert problems == []


def test_trade_date_is_the_execution_date_not_the_file_date():
    # executed on the last trading day of the year; the document and file name are dated in January
    record, problems = parse("2026-01-02-Contract-note-DE0000000001.pdf", "Contract note",
                             "Execution 30.12.2025 17:29:59 Exchange ID 1234", "Type Security Quantity Price Amount",
                             "Sell Sample Corp B 4.00 pc. 25.105 EUR 100.42 EUR", "Order fees -0.99 EUR", "Credit 99.43 EUR")
    assert (record["type"], record["date"]) == ("sell", "2025-12-30")
    assert problems == []


def test_dividend_date_is_the_value_date():
    # booking date in December, value (payment) date in January; dates printed with and without a space
    for credit_line in ("31.12.202502.01.2026 Credit 0.25 EUR 5 1.25 EUR", "31.12.2025 02.01.2026 Credit 0.25 EUR 5 1.25 EUR"):
        record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, credit_line, "Taxes -0.33 EUR", "Total 0.92 EUR")
        assert record["date"] == "2026-01-02"
        assert problems == []


def test_missing_document_dates_are_flagged():
    record, problems = parse(OLD_NAME, "Contract note", "Type Security Quantity Price Amount",
                             "Buy Small Cap Co 15.00 pc. 3.120 EUR 46.80 EUR", "Order fees +0.99 EUR", "Debit 47.79 EUR")
    assert record["date"] == "2026-01-31"   # the file name's date
    assert problems == ["execution date not found"]
    record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, "Credit 0.25 EUR 5 1.25 EUR", "Taxes -0.33 EUR",
                             "Total 0.92 EUR")
    assert record["date"] == "2026-04-15"
    assert problems == ["value date not found"]


def test_check_flags_a_misread_price():
    lines = [*HEADER, "Buy Small Cap Co 15.00 pc. 3.120 EUR 46.80 EUR", "Order fees +0.99 EUR", "Debit 47.79 EUR"]
    record, _ = parse(NEW_NAME, *lines)
    record["price"] = 0.312   # as if a digit had been lost while reading
    problems = source_b.check_source_b(record, "\n".join(lines))
    assert len(problems) == 1 and problems[0].startswith("quantity x price")


def test_check_flags_a_cost_line_the_parser_does_not_read():
    record, problems = parse(OLD_NAME, *HEADER, "Buy Sample Corp 10.00 pc. 50.00 EUR 500.00 EUR",
                             "Order fees +0.99 EUR", "Financial transaction tax +1.50 EUR", "Debit 502.49 EUR")
    assert record["broker_fee"] == "0.99"
    assert len(problems) == 1 and "Debit is 502.49" in problems[0]


def test_check_flags_a_deduction_line_the_parser_does_not_read():
    record, problems = parse(DIVIDEND_NAME, *DIVIDEND_HEADER, "15.04.2026 16.04.2026 Credit 0.22 EUR 5 1.10 EUR",
                             "Other deduction -0.17 EUR", "Taxes -0.11 EUR", "Total 0.82 EUR")
    assert record["tax_withheld"] == "0.11"
    assert len(problems) == 1 and "Total is 0.82" in problems[0]


def test_contract_note_without_trade_line_is_flagged():
    record, problems = parse(OLD_NAME, *HEADER, "Some layout the parser does not know 5 EUR")
    assert record["type"] == "UnknownType"
    assert problems == ["no trade line found"]


def test_corporate_action_without_dividend_line_is_not_flagged():
    record, problems = parse(DIVIDEND_NAME, "Stock split", "Entitled security Sample Split AG", "Ratio 1 : 4")
    assert record["type"] == "UnknownType"
    assert problems == []


if __name__ == "__main__":
    tests = [test for name, test in list(globals().items()) if name.startswith("test_")]
    for test in tests:
        test()
    print(f"All {len(tests)} Source B parser tests passed.")
