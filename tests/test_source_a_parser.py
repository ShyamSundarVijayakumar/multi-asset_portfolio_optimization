"""Tests for the Source A parser: extract_source_a and check_source_a.

The page texts are made up in the layout of the bank's statements after OCR (English and German pages) and hold
no real account data. Run from the project root:  python tests/test_source_a_parser.py   (pytest also finds them)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))   # project root, so 'src' imports as in the notebooks
from src.data.parsers import source_a

ISIN = "US000SAMPL04"   # made up, with a valid check digit
FILE = Path("OCR_statement.pdf")


def page(*lines):
    return "\n".join(lines)


BUY_EN = page("N 2 6 Securities settlement", "a Purchase", "We have bought for you Berlin, 02.01.2026", "Security ISIN",
              f"SAMPLE TECH INC. DL-,0001 {ISIN}", "Nominal value / Quantity Price Market value",
              "9.98801 unit(s) 50.12 EUR 500.60 EUR", "Trade", "Trading date, time: 30.12.2025 10:01:35",
              "Order type: Market order", "Value date Amount debited", "02.01.2026 500.60 EUR")
BUY_DE = page("N 2 6 Wertpapierabrechnung", "Wir haben für Sie gekauft Berlin, 02.01.2026", "Wertpapier ISIN",
              f"SAMPLE TECH INC. DL-,0001 {ISIN}", "Nominal/Anzahl Kurs Kurswert", "9,98801 Stück 50,12 EUR 500,60 EUR",
              "Handel", "Handelsdatum, Uhrzeit: 30.12.2025 10:01:35", "Valuta Betrag zu Ihren Lasten", "02.01.2026 500,60 EUR")
SELL_EN = page("N 2 6 Securities settlement", "— Sell order", "Berlin, 05.01.2026", "We have sold for you", "Security ISIN",
               f"SAMPLE INC.CL C DL-,001 {ISIN}", "Nominal value / Quantity Price Market value",
               "1,04880 unit(s) 150,76 EUR 158,12 EUR", "Trade", "Trading date, time: 30.12.2025 15:00:54",
               "Tax calculation", "Realised gain: 0,34 EUR", "Partial exemption for investment funds (0%): 0,00 EUR",
               "Taxable gross amount: 0,34 EUR", "Settlement", "Market value: 158,12 EUR", "Capital gains tax: 0,09 EUR",
               "Solidarity surcharge: 0,00 EUR", "Church tax: 0,00 EUR", "Broker service fee 0,90 EUR",
               "Value date Amount credited", "05.01.2026 157,13 EUR",
               "1. 0,00 EUR of the available loss offset balance - general was used. The remaining amount is therefore 0,00 EUR.")
SELL_DE = page("N 2 6 Wertpapierabrechnung", "— Verkauf", "Wir haben für Sie verkauft Berlin, 05.01.2026", "Wertpapier ISIN",
               f"SAMPLE INC.CL C DL-,001 {ISIN}", "Nominal/Anzahl Kurs Kurswert", "1,04880 Stück 150,76 EUR 158,12 EUR",
               "Handel", "Handelsdatum, Uhrzeit: 30.12.2025 15:00:54", "Steuerberechnung", "Realisierter Gewinn: 0,34 EUR",
               "Abrechnung", "Kurswert: 158,12 EUR", "Kapitalertragssteuer: 0,09 EUR", "Solidaritatszuschlag: 0,00 EUR",
               "Kirchensteuer: 0,00 EUR", "Brokerservice Gebühr 0,90 EUR", "Valuta Betrag zu Ihren Gunsten",
               "05.01.2026 157,13 EUR")
DIVIDEND_EN = page("N 2 6 Securities settlement", "— Distribution", "You have received a dividend Berlin, 16.06.2026",
                   "Security ISIN", f"SAMPLE AG VZO O.N. {ISIN}", "Position size/units Payment per unit Total income",
                   "5.99699 unit(s) 0.0890 EUR 0.53 EUR", "Total income: 0.53 EUR", "Tax assessment base: 0.53 EUR",
                   "German withholding tax: 0.13 EUR", "German solidarity surcharge: 0.00 EUR", "Church tax: 0.00 EUR",
                   "Total amount of withheld taxes: 0.13 EUR", "Value date Amount credited", "15.06.2026 0.40 EUR")
DIVIDEND_DE = page("N 2 6 Wertpapierabrechnung", "— Ausschüttung", "Sie haben eine Ausschüttung erhalten Berlin, 16.06.2026",
                   "Wertpapier ISIN", f"SAMPLE AG VZO O.N. {ISIN}", "Positionsgröße / Anteile Auszahlung pro Stück Gesamteinnahme",
                   "5,99699 Stück 0,0890 EUR 0,53 EUR", "Gesamteinnahme: 0,53 EUR",
                   "Einbehaltene deutsche Kapitalertragsteuer: 0,13 EUR", "Einbehaltener deutscher Solidaritätszuschlag: 0,00 EUR",
                   "Einbehaltene deutsche Kirchensteuer: 0,00 EUR", "Gesamtbetrag der einbehaltenen Steuern: 0,13 EUR",
                   "Valuta Betrag zu Ihren Gunsten", "15.06.2026 0,40 EUR")
DIVIDEND_USD_EN = page("N 2 6 Securities settlement", "— Distribution", "You have received a dividend Berlin, 16.06.2026",
                       "Security ISIN", f"SAMPLE INC. DL-,01 {ISIN}", "Position size/units Payment per unit Total income",
                       "7.83919 unit(s) 0.0890 USD 0.70 USD", "Exchange rate: 1.1745 EUR/USD", "Dividend: 0.59 EUR",
                       "International withholding tax: 0.09 EUR", "Chargeable withholding tax: 0.09 EUR", "Subtotal: 0.50 EUR",
                       "Total income: 0.50 EUR", "Reduction of the assessment base by foreign withholding tax: -0.36 EUR",
                       "Tax assessment base: 0.23 EUR", "German withholding tax: 0.06 EUR",
                       "German solidarity surcharge: 0.00 EUR", "Church tax: 0.00 EUR",
                       "Total amount of withheld taxes: 0.15 EUR", "Value date Amount credited", "15.06.2026 0.44 EUR")
DIVIDEND_USD_DE = page("N 2 6 Wertpapierabrechnung", "— Ausschüttung", "Sie haben eine Dividende erhalten Berlin, 16.06.2026",
                       "Wertpapier ISIN", f"SAMPLE INC. DL-,01 {ISIN}",
                       "Positionsgröße / Anteile Auszahlung pro Stück Gesamteinnahme", "7,83919 Stück 0,0890 USD 0,70 USD",
                       "Devisenkurs: 1,1745 EUR/USD", "Dividende: 0,59 EUR", "Gezahlte ausländische Quellensteuer: 0,09 EUR",
                       "Anrechenbare ausländische Quellensteuer: 0,09 EUR", "Zwischensumme: 0,50 EUR", "Gesamteinnahme: 0,50 EUR",
                       "Reduktion der Bemessungsgrundlage durch ausländische Quellensteuer: -0,36 EUR",
                       "Steuerliche Bemessungsgrundlage: 0,23 EUR", "Einbehaltene deutsche Kapitalertragsteuer: 0,06 EUR",
                       "Einbehaltener deutscher Solidaritatszuschlag: 0,00 EUR", "Einbehaltene deutsche Kirchensteuer: 0,00 EUR",
                       "Gesamtbetrag der einbehaltenen Steuern: 0,15 EUR", "Valuta Betrag zu Ihren Gunsten", "15.06.2026 0,44 EUR")


def parse(*pages):
    record = source_a.extract_source_a(FILE, list(pages))
    return record, source_a.check_source_a(record, list(pages))


def test_buy_reads_the_english_page_and_the_trading_date():
    record, problems = parse(BUY_EN, BUY_DE)
    assert (record["type"], record["date"], record["isin"]) == ("buy", "30.12.2025", ISIN)   # not the value date 02.01.2026
    assert (record["quantity"], record["price"], record["currency"]) == (9.98801, 50.12, "EUR")
    assert (record["security_name"], record["broker_fee"], record["tax_withheld"]) == ("SAMPLE_TECH_INC.", "0.00", "0.00")
    assert problems == []


def test_sell_with_taxes_fee_and_comma_decimals_on_the_english_page():
    record, problems = parse(SELL_EN, SELL_DE)
    assert (record["type"], record["date"], record["quantity"], record["price"]) == ("sell", "30.12.2025", 1.0488, 150.76)
    assert (record["tax_withheld"], record["broker_fee"], record["security_name"]) == ("0.09", "0.90", "SAMPLE_INC.CL_C")
    assert problems == []


def test_dividend_uses_the_value_date_and_the_tax_total():
    record, problems = parse(DIVIDEND_EN, DIVIDEND_DE)
    assert (record["type"], record["date"], record["quantity"], record["price"]) == ("dividend", "15.06.2026", 5.99699, 0.089)
    assert (record["tax_withheld"], record["dividend_after_taxes"], record["security_name"]) == ("0.13", "0.40", "SAMPLE_AG")
    assert problems == []


def test_german_only_statements():
    # a German sell used to be read as a buy ('Kauf' inside 'Verkauf') and lost its taxes and fee
    for pages, expected in (([BUY_DE], ("buy", "30.12.2025", "0.00", "0.00")),
                            ([SELL_DE], ("sell", "30.12.2025", "0.09", "0.90")),
                            ([DIVIDEND_DE], ("dividend", "15.06.2026", "0.13", "0.00"))):
        record, problems = parse(*pages)
        assert (record["type"], record["date"], record["tax_withheld"], record["broker_fee"]) == expected
        assert problems == []
    record, _ = parse(DIVIDEND_DE)
    assert (record["quantity"], record["dividend_after_taxes"]) == (5.99699, "0.40")


def test_ocr_without_umlauts():
    text = SELL_DE.replace("für", "fur").replace("Stück", "Stuck").replace("Gebühr", "Gebuhr")
    record, problems = parse(text)
    assert (record["type"], record["quantity"], record["broker_fee"]) == ("sell", 1.0488, "0.90")
    assert problems == []


def test_names_lose_par_value_and_share_type_only():
    for raw, clean in (("MICROSOFT DL-,00000625", "MICROSOFT"), ("SAMPLE CORP. DL-,001", "SAMPLE_CORP."),
                       ("SAMPLE AG VZO", "SAMPLE_AG"), ("SAMPLE SE NA O.N.", "SAMPLE_SE"), ("SAMPLE PLC EO 1", "SAMPLE_PLC"),
                       ("SAMPLE AG INH. O.N.", "SAMPLE_AG"), ("STEINHOFF INTERNATIONAL", "STEINHOFF_INTERNATIONAL"),
                       ("SAMPLE INC. DL-,O1", "SAMPLE_INC."), ("MICROSOFT DL-,O0000625", "MICROSOFT"),   # OCR: O for 0
                       ("SAMPLE AG 0.N.", "SAMPLE_AG"), ("SAMPLE PLC EO 1", "SAMPLE_PLC")):
        assert source_a._a_clean_name(raw) == clean


def test_long_name_over_two_lines():
    text = BUY_EN.replace(f"SAMPLE TECH INC. DL-,0001 {ISIN}", f"SAMPLE WORLD EQUITY UCITS ETF\nUSD (ACC) {ISIN}")
    record, problems = parse(text)
    assert (record["security_name"], record["isin"]) == ("SAMPLE_WORLD_EQUITY_UCITS_ETF_USD_(ACC)", ISIN)
    assert problems == []


def test_isin_letters_o_and_i_read_as_digits():
    # OCR reads 0 as O (and 1 as I); after the country code they are read as digits when that passes the check digit
    for printed, isin in (("DE000SAMPL0O", "DE000SAMPL00"), ("DEOOOSAMPLOO", "DE000SAMPL00"),
                          ("DEOOOSMPL5O2", "DE000SMPL502")):   # the last one passes the check digit as printed, by chance
        record, problems = parse(BUY_EN.replace(ISIN, printed))
        assert record["isin"] == isin and problems == []
    record, problems = parse(BUY_EN.replace(ISIN, "US000SAMPL05"))
    assert problems == ["ISIN not found or its check digit is wrong (misread by OCR?)"]


def test_name_is_read_when_ocr_spoiled_the_isin():
    # OCR made 13 characters of the 12 (three zeros read as 'O0O0'): the ISIN comes from the other page, the name too
    record, problems = parse(BUY_EN.replace(ISIN, "USO0O0SAMPL04"), BUY_DE)
    assert (record["isin"], record["security_name"]) == (ISIN, "SAMPLE_TECH_INC.") and problems == []
    record = source_a.extract_source_a(FILE, [BUY_EN.replace(ISIN, "USO0O0SAMPL04")], ISIN)   # typed in from the scan
    assert record["security_name"] == "SAMPLE_TECH_INC."


def test_isin_misread_on_one_page_is_taken_from_the_other():
    record, problems = parse(BUY_EN.replace(ISIN, "US000SAMPL05"), BUY_DE)
    assert record["isin"] == ISIN and problems == []
    record, problems = parse(BUY_EN, BUY_DE.replace(ISIN, "DE000SAMPL00"))   # two different valid ISINs
    assert problems == ["the pages show different ISINs (one misread by OCR)"]


def test_missing_trading_date_is_flagged():
    record, problems = parse(BUY_EN.replace("Trading date, time: 30.12.2025 10:01:35", "Trade time 10:01:35"))
    assert record["date"] == "00.00.0000"
    assert problems == ["trading date not found"]


def test_check_flags_a_cost_line_the_parser_does_not_read():
    text = SELL_EN.replace("Broker service fee 0,90 EUR", "Broker service fee 0,90 EUR\nExchange fee 0,50 EUR").replace(
        "05.01.2026 157,13 EUR", "05.01.2026 156,63 EUR")
    record, problems = parse(text)
    assert len(problems) == 1 and "settled amount is 156.63" in problems[0]


def test_check_flags_a_tax_line_the_parser_does_not_read():
    text = DIVIDEND_EN.replace("Church tax: 0.00 EUR", "Church tax: 0.00 EUR\nOther tax deducted 0.10 EUR").replace(
        "Total amount of withheld taxes: 0.13 EUR", "Total amount of withheld taxes: 0.23 EUR").replace(
        "15.06.2026 0.40 EUR", "15.06.2026 0.30 EUR")
    record, problems = parse(text)
    assert problems[0] == "tax lines add up to 0.13, but the printed total is 0.23"


def test_isin_unreadable_on_both_pages_uses_the_page_that_adds_up_and_the_typed_in_isin():
    # price misread on the English page, ISIN misread on both pages: the German page's numbers are used and only
    # the ISIN is reported, until it is typed in from the scan
    pages = [BUY_EN.replace(ISIN, "US000SAMPL05").replace("50.12 EUR 500.60", "50.72 EUR 500.60"),
             BUY_DE.replace(ISIN, "US000SAMPL06")]
    record, problems = parse(*pages)
    assert record["price"] == 50.12
    assert problems == ["ISIN not found or its check digit is wrong (misread by OCR?)"]
    record = source_a.extract_source_a(FILE, pages, ISIN)
    assert (record["isin"], record["price"]) == (ISIN, 50.12)
    assert source_a.check_source_a(record, pages, ISIN) == []


def test_number_misread_on_one_page_is_taken_from_the_other():
    record, problems = parse(BUY_EN.replace("50.12 EUR 500.60", "50.72 EUR 500.60"), BUY_DE)
    assert (record["price"], record["quantity"]) == (50.12, 9.98801) and problems == []


def test_check_flags_a_misread_quantity():
    record, problems = parse(BUY_EN.replace("9.98801 unit(s)", "9.08801 unit(s)"),
                             BUY_DE.replace("9,98801 Stück", "9,08801 Stück"))
    assert len(problems) == 1 and problems[0].startswith("quantity x price")


def test_dividend_in_usd_counts_withholding_tax_paid_but_not_information_lines():
    # taxes deducted: foreign withholding tax paid 0.09 + German 0.06; 'Chargeable withholding tax' and the
    # 'Reduction of the assessment base' are information lines, not taxes
    for pages in ([DIVIDEND_USD_EN, DIVIDEND_USD_DE], [DIVIDEND_USD_DE]):
        record, problems = parse(*pages)
        assert (record["tax_withheld"], record["dividend_after_taxes"]) == ("0.15", "0.44")
        assert (record["price"], record["currency"]) == (round(0.089 / 1.1745, 6), "EUR")   # through the exchange rate
        assert problems == []


def test_page_without_buy_sell_or_dividend_is_flagged():
    record, problems = parse(page("N 2 6 Account statement", "Opening balance 100,00 EUR"))
    assert record["type"] == "UnknownType"
    assert problems == ["no buy, sell or dividend found"]


if __name__ == "__main__":
    tests = [test for name, test in list(globals().items()) if name.startswith("test_")]
    for test in tests:
        test()
    print(f"All {len(tests)} Source A parser tests passed.")
