"""Source A: bank statements (buy, sell, dividend) from scanned PDFs, read after OCR has added a text layer."""
import re
from pathlib import Path


# A statement has an English page ('Securities settlement') and a German page ('Wertpapierabrechnung'), or only the
# German one. Every page that names a buy, sell or dividend is read, and every pattern below takes both languages.
# OCR may drop umlauts ('fur', 'Stuck', 'Gebuhr'), so letters around them are matched loosely.
SOURCE_A_TYPES = (
    ("buy", re.compile(r"We have bought for you|Wir haben f\w*r Sie gekauft", re.I)),
    ("sell", re.compile(r"We have sold for you|Wir haben f\w*r Sie verkauft", re.I)),
    ("dividend", re.compile(r"You have received an? (?:dividend|distribution)|"
                            r"Sie haben eine (?:Dividende|Aussch\w*ttung) erhalten", re.I)),
)
# header above the security line ('Security ISIN' / 'Wertpapier ISIN'); the security line ends with the ISIN
SOURCE_A_SECURITY_HEADER = re.compile(r"^(?:Security|Wertpapier)\s+ISIN\b")
SOURCE_A_ISIN = re.compile(r"\b([A-Z]{2}[A-Z0-9]{10})\b")
# quantity line, e.g. '9.98801 unit(s) 50.12 EUR 500.62 EUR' / '9,98801 Stück 50,12 EUR 500,62 EUR': quantity,
# price (dividends: payment per unit), its currency, market value (dividends: total income), its currency
SOURCE_A_QUANTITY = re.compile(r"(-?[\d.,]+)\s+(?:unit\(s\)|St\w*ck)\s+(-?[\d.,]+)\s+([A-Z]{3})\s+(-?[\d.,]+)\s+([A-Z]{3})")
# trading date of a buy / sell, e.g. 'Trading date, time: 30.12.2025 10:01:35' / 'Handelsdatum, Uhrzeit: 30.12.2025 ...'
SOURCE_A_TRADING_DATE = re.compile(r"(?:Trading date|Handelsdatum)\D{0,20}(\d{2}\.\d{2}\.\d{4})")
# settlement: header 'Value date Amount debited / credited' or 'Valuta Betrag zu Ihren Lasten / Gunsten', and on
# the next line the value date and the amount, e.g. '02.01.2026 500,77 EUR'
SOURCE_A_SETTLEMENT_HEADER = re.compile(r"^(?:Value date|Valuta)\b")
SOURCE_A_SETTLEMENT = re.compile(r"^(\d{2}\.\d{2}\.\d{4})\s+(-?[\d.,]+)\s+([A-Z]{3})\b")
# dividend paid in a foreign currency: the exchange rate ('Exchange rate: 1.1745 EUR/USD' = USD per EUR) and the
# dividend in EUR ('Dividend: 0.06 EUR')
SOURCE_A_EXCHANGE_RATE = re.compile(r"^(?:Exchange rate|Devisenkurs)\s*:?\s*([\d.,]+)\s*EUR/([A-Z]{3})")
SOURCE_A_DIVIDEND_EUR = re.compile(r"^(?:Dividend|Dividende|Distribution|Aussch\w*ttung)\s*:?\s*(-?[\d.,]+)\s*EUR", re.I)
# taxes deducted, added up as printed: German capital gains / withholding tax, solidarity surcharge, church tax and
# foreign withholding tax paid, e.g. 'Capital gains tax: 0,09 EUR', 'International withholding tax: 0.01 EUR',
# 'Einbehaltene deutsche Kapitalertragsteuer: 0,01 EUR'. The label starts the line, so information lines such as
# 'Chargeable withholding tax' or 'Reduction of the assessment base by foreign withholding tax' are not counted.
SOURCE_A_TAX = re.compile(r"^(?:(?:German|Einbehaltene?r? deutsche?r?)\s+)?"
                          r"(?:International withholding tax|withholding tax|solidarity surcharge|Church tax|"
                          r"Capital gains tax|Gezahlte ausl\w*ndische Quellensteuer|Kapitalertrags?steuer|"
                          r"Solidarit\w*zuschlag|Kirchensteuer)\s*:?\s*(-?[\d.,]+)\s*EUR", re.I)
# the tax total a dividend prints, e.g. 'Total amount of withheld taxes: 0,43 EUR'
SOURCE_A_TAX_TOTAL = re.compile(r"(?:Total amount of withheld taxes|Gesamtbetrag der einbehaltenen Steuern)\s*:?\s*"
                                r"(-?[\d.,]+)\s*EUR", re.I)
# fee lines, e.g. 'Broker service fee 0,90 EUR' / 'Brokerservice Gebühr 0,90 EUR'
SOURCE_A_FEE = re.compile(r"(?:Broker service fee|Brokerservice Geb\w*hr|Commission)\s*:?\s*(-?[\d.,]+)\s*EUR", re.I)
# endings of German standard short names that are not part of the company name: par value as a currency code and
# amount ('DL-,0001' = USD 0.0001, 'EO 1' = EUR 1), 'O.N.' (no par value) and the share type ('INH' bearer,
# 'NA' / 'NAM.' registered, 'VZO' / 'VZ' preferred, 'ST' ordinary)
SOURCE_A_PAR_CURRENCIES = "DL|EO|SF|LS|YN|DK|SK|NK|HD|CD|AD"
SOURCE_A_SHARE_TYPES = {"ON", "INH", "NA", "NAM", "VZO", "VZ", "ST"}
# printed amounts are rounded to cents one by one, so sums may differ from a printed total by a few cents
SOURCE_A_CENTS = 0.03


def _a_number(val):
    """Float from a number with ',' or '.' as decimal separator. These statements print decimals in every number,
    so the last separator is the decimal one ('1.234,56', '1,234.56', '9,98801', '0.0890')."""
    sign, digits = (-1, val[1:]) if val.startswith("-") else (1, val)
    last = max(digits.rfind(","), digits.rfind("."))
    if last == -1:
        return sign * float(digits)
    return sign * float(re.sub(r"[.,]", "", digits[:last]) + "." + digits[last + 1:])


def _a_decimals(val):
    """Number of decimals printed in a number, e.g. 2 for '50,12'."""
    last = max(val.rfind(","), val.rfind("."))
    return 0 if last == -1 else len(val) - last - 1


def _a_isin_valid(isin):
    """ISIN check digit: letters count as 10-35, then every second digit from the right is doubled (Luhn)."""
    if not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{9}\d", isin):
        return False
    digits = "".join(str(int(char, 36)) for char in isin[:-1])
    total = 0
    for position, digit in enumerate(reversed(digits)):
        value = int(digit) * (2 if position % 2 == 0 else 1)
        total += value // 10 + value % 10
    return (10 - total % 10) % 10 == int(isin[-1])


def _a_isin(raw):
    """The ISIN with the letters O and I after the country code read as 0 and 1, when that passes the check digit;
    else as printed. OCR mixes these up, and ISINs avoid the letters O and I for that reason. Reading them as digits
    comes first because a misread ISIN can pass the check digit by chance (about one in ten)."""
    fixed = raw[:2] + raw[2:].replace("O", "0").replace("I", "1")
    return fixed if _a_isin_valid(fixed) else raw


def _a_clean_name(name):
    """Company name without the par value and share type at the end of a German standard short name, e.g.
    'SAMPLE AG VZO O.N.' -> 'SAMPLE_AG', 'SAMPLE CORP. DL-,001' -> 'SAMPLE_CORP.'. OCR may read the digits 0 and 1
    in these endings as the letters O, I or L ('DL-,O1', '0.N.'), so those count as digits there."""
    words = name.split()
    while len(words) > 1:
        last = words[-1].upper()
        if (last.replace(".", "").replace("0", "O") in SOURCE_A_SHARE_TYPES
                or re.fullmatch(rf"(?:{SOURCE_A_PAR_CURRENCIES})[-.,]+[0-9OIL]+\.?", last)):
            words.pop()                                    # 'VZO', 'O.N.', 'DL-,001'
        elif (len(words) > 2 and re.fullmatch(r"[0-9OIL]+(?:[.,][0-9OIL]+)?", last) and re.search(r"\d", last)
              and re.fullmatch(SOURCE_A_PAR_CURRENCIES, words[-2].upper())):
            del words[-2:]                                 # 'EO 1'
        else:
            break
    return "_".join(words)


def _read_page(text):
    """What one page says, as found in its text; None if the page names no buy, sell or dividend."""
    record_type = next((name for name, pattern in SOURCE_A_TYPES if pattern.search(text)), None)
    if record_type is None:
        return None
    lines = [line.strip() for line in text.split("\n")]
    found = {"type": record_type, "isin": None, "name": None, "quantity": None, "trading_date": None,
             "settlement": None, "rate": None, "dividend_eur": None, "taxes": [], "tax_total": None, "fees": []}

    for i, line in enumerate(lines):
        # security: the lines after the header up to the one ending with the ISIN (a long name may wrap)
        if found["isin"] is None and found["name"] is None and SOURCE_A_SECURITY_HEADER.search(line):
            for j in range(i + 1, min(i + 4, len(lines))):
                isins = SOURCE_A_ISIN.findall(lines[j])
                if isins:
                    found["isin"] = _a_isin(isins[-1])
                    found["name"] = " ".join(lines[i + 1:j] + [lines[j][:lines[j].rfind(isins[-1])]]).strip()
                    break
            else:   # no 12-character ISIN (OCR added or lost a character): the name is the line without its last word
                if i + 1 < len(lines):
                    found["name"] = re.sub(r"\s*\S+$", "", lines[i + 1]) or None
        if found["quantity"] is None:
            found["quantity"] = SOURCE_A_QUANTITY.search(line)
        if found["trading_date"] is None and SOURCE_A_TRADING_DATE.search(line):
            found["trading_date"] = SOURCE_A_TRADING_DATE.search(line).group(1)
        if found["settlement"] is None and SOURCE_A_SETTLEMENT_HEADER.search(line) and i + 1 < len(lines):
            found["settlement"] = SOURCE_A_SETTLEMENT.search(lines[i + 1])
        rate = SOURCE_A_EXCHANGE_RATE.search(line)
        if rate:
            found["rate"] = (_a_number(rate.group(1)), rate.group(2))
        dividend = SOURCE_A_DIVIDEND_EUR.search(line)
        if dividend and found["dividend_eur"] is None:
            found["dividend_eur"] = _a_number(dividend.group(1))
        total = SOURCE_A_TAX_TOTAL.search(line)
        if total:
            found["tax_total"] = _a_number(total.group(1))
        tax = SOURCE_A_TAX.search(line)
        if tax:
            found["taxes"].append(_a_number(tax.group(1)))
        found["fees"] += [_a_number(fee) for fee in SOURCE_A_FEE.findall(line)]
    return found


def _record(file_path, found, isin):
    """The record for one page: what extract_source_a returns when that page is the one used."""
    data = {
        "file_original": file_path.name,
        "date": "00.00.0000",
        "isin": isin or found["isin"] or "UnknownISIN",
        "security_name": _a_clean_name(found["name"]) if found["name"] else "Unknown",
        "type": found["type"],
        "quantity": "0.00",
        "price": "0.00",
        "currency": "EUR",
        "tax_withheld": f"{sum(found['taxes']):.2f}",
        "broker_fee": f"{sum(found['fees']):.2f}",
        "dividend_after_taxes": "0.00"
    }
    settlement = found["settlement"]
    date = found["trading_date"] if found["type"] in ("buy", "sell") else (settlement and settlement.group(1))
    if date:
        data['date'] = date
    quantity = found["quantity"]
    if quantity:
        data['quantity'] = round(_a_number(quantity.group(1)), 8)
        price, currency = _a_number(quantity.group(2)), quantity.group(3)
        if found["type"] == "dividend" and currency != "EUR":       # dividend paid in a foreign currency
            if found["rate"] and found["rate"][1] == currency:
                price, currency = price / found["rate"][0], "EUR"    # e.g. 0.0089 USD / 1.1745 USD per EUR
            elif quantity.group(5) == "EUR" and data['quantity']:
                price, currency = _a_number(quantity.group(4)) / data['quantity'], "EUR"
        data['price'], data['currency'] = round(price, 6), currency
    if found["type"] == "dividend" and settlement:
        data['dividend_after_taxes'] = f"{_a_number(settlement.group(2)):.2f}"
    return data


def _problems(record, found):
    """What does not add up in a record, checked against the page it was read from."""
    problems = []
    if not _a_isin_valid(record['isin']):
        problems.append("ISIN not found or its check digit is wrong (misread by OCR?)")
    quantity, settlement = found["quantity"], found["settlement"]
    if found["type"] in ("buy", "sell") and found["trading_date"] is None:
        problems.append("trading date not found")
    if found["type"] == "dividend" and settlement is None:
        problems.append("value date not found")
    if quantity is None or settlement is None:
        return problems + ["quantity line or settled amount not found"]

    units, price, amount = _a_number(quantity.group(1)), _a_number(quantity.group(2)), _a_number(quantity.group(4))
    rounding = (units * 0.5 * 10 ** -_a_decimals(quantity.group(2))
                + abs(price) * 0.5 * 10 ** -_a_decimals(quantity.group(1)) + 0.02)
    if quantity.group(3) == quantity.group(5) and abs(units * price - amount) > rounding:
        problems.append(f"quantity x price = {units * price:.2f}, but the amount is {amount:.2f}")

    taxes, fees = sum(found["taxes"]), sum(found["fees"])
    if found["tax_total"] is not None and abs(taxes - found["tax_total"]) > SOURCE_A_CENTS:
        problems.append(f"tax lines add up to {taxes:.2f}, but the printed total is {found['tax_total']:.2f}")
    settled, settled_currency = _a_number(settlement.group(2)), settlement.group(3)
    if quantity.group(5) != settled_currency and found["type"] == "dividend" and found["dividend_eur"] is not None:
        amount = found["dividend_eur"]                               # dividend in EUR, printed below the rate
    elif quantity.group(5) != settled_currency:
        return problems                                              # amounts in different currencies
    expected = amount + fees + taxes if found["type"] == "buy" else amount - fees - taxes
    if abs(expected - settled) > SOURCE_A_CENTS:
        sign = "+" if found["type"] == "buy" else "-"
        problems.append(f"amount {sign} fees and taxes = {expected:.2f}, but the settled amount is {settled:.2f}")
    return problems


def _page_results(file_path, pages, isin=None):
    """(record, problems, found) for every page that names a buy, sell or dividend, in page order. The ISIN is the
    one given, else the first one on any page that passes its check digit, as OCR may misread it on one page only;
    pages showing two different valid ISINs are reported, as one of them must be misread."""
    founds = [found for found in map(_read_page, pages) if found]
    valid = [found["isin"] for found in founds if found["isin"] and _a_isin_valid(found["isin"])]
    name = next((found["name"] for found in founds if found["name"]), None)
    results = []
    for found in founds:
        found["name"] = found["name"] or name   # a page whose security line OCR spoiled takes the name from another
        record = _record(file_path, found, isin or (valid[0] if valid else None))
        problems = _problems(record, found)
        if not isin and len(set(valid)) > 1:
            problems.append("the pages show different ISINs (one misread by OCR)")
        results.append((record, problems, found))
    return results


def extract_source_a(file_path, pages, isin=None):
    """One record from a source A statement, given the text of its pages, and the ISIN if OCR cannot read it on any
    page (typed in from the scan).

    Each page in English or German is read; the record comes from the page with the fewest problems (see
    check_source_a), the first one if several are equal, so a number OCR misread on one page is taken from the
    other. The date is the trading
    date of a buy or sell and the value (payment) date of a dividend, written 'DD.MM.YYYY'. Quantity and price keep
    their decimals (fractional shares); money is rounded to cents. Taxes deducted (German taxes and foreign
    withholding tax paid) and fees are added up as printed. A dividend paid in a foreign currency gets its price in
    EUR through the printed exchange rate. The name loses the par value and share type of the German short name.
    A statement that names no buy, sell or dividend keeps type 'UnknownType'."""
    results = _page_results(Path(file_path), pages, isin)
    if not results:
        return {"file_original": Path(file_path).name, "date": "00.00.0000", "isin": "UnknownISIN",
                "security_name": "Unknown", "type": "UnknownType", "quantity": "0.00", "price": "0.00",
                "currency": "EUR", "tax_withheld": "0.00", "broker_fee": "0.00", "dividend_after_taxes": "0.00"}
    return min(results, key=lambda result: len(result[1]))[0]


def check_source_a(record, pages, isin=None):
    """Problems found when a source A record is checked against its own statement (and the ISIN typed in for it, if
    any, as given to extract_source_a); an empty list means it adds up.

    Reported: no buy, sell or dividend; an ISIN that is missing or fails its check digit (an OCR misread); a missing
    trading date (buy / sell) or value date (dividend); quantity x price differing from the market value (dividends:
    units x payment per unit from total income) by more than the rounding of the printed numbers; tax lines that do
    not add up to a printed tax total; and the settled amount differing from market value + fees + taxes (buy) or
    market value - fees - taxes (sell, dividend; a foreign-currency dividend uses its EUR amount). A cost or tax line
    the parser does not read therefore shows up as a problem. Sums may differ by up to 3 cents, as each printed
    amount is rounded on its own."""
    results = _page_results(Path(record['file_original']), pages, isin)
    if not results:
        return ["no buy, sell or dividend found"]
    for page_record, problems, found in results:
        if page_record == record:
            return problems
    return _problems(record, results[0][2])
