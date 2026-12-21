"""Source B: contract notes (buy / sell) and corporate actions (dividends) from text PDFs."""
import re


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
# execution line of a contract note, e.g. 'Execution 30.12.2025 12:44:18 Exchange ID 1234': the trade date
SOURCE_B_EXECUTION = re.compile(r"\bExecution\s+(\d{2}\.\d{2}\.\d{4})\b")
# dates in front of a dividend's credit line, e.g. '15.04.202616.04.2026 Credit': booking date, then value date
SOURCE_B_CREDIT_DATES = re.compile(r"(\d{2}\.\d{2}\.\d{4})\s*(\d{2}\.\d{2}\.\d{4})?\s*Credit\b")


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


def _b_date(val):
    """'15.04.2026' -> '2026-04-15', the date format of this source's records."""
    day, month, year = val.split(".")
    return f"{year}-{month}-{day}"


def extract_source_b(file_path, text):
    """One record from the first page of a source B contract note or corporate-actions file.

    The file kind decides what is read: a contract note only as a buy / sell, a corporate action only
    as a dividend (a sell's 'Credit' line is the sale proceeds, not a dividend). The date is the trade's
    execution date or the dividend's value (payment) date, as printed in the document; the ISIN comes from
    the file name, and so does the date when the document has none. Quantity and price keep their decimals
    (fractional shares); money is rounded to cents. Tax lines are added up. A dividend paid in a foreign
    currency gets its price in EUR (gross amount in EUR / quantity). A file whose trade or credit line is not
    found keeps type 'UnknownType', so it can be spotted."""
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

    # 1. ISIN and a first date from the file name ('YYYY-MM-DD' followed later by the ISIN, both name styles);
    # the date printed in the document replaces that date below
    file_match = re.search(r"(\d{4}-\d{2}-\d{2}).*?([A-Z]{2}[A-Z0-9]{10})", file_path.name)
    if file_match:
        data['date'] = file_match.group(1)
        data['isin'] = file_match.group(2)

    taxes = 0.0
    for line in text.split('\n'):
        line = line.strip()

        # 2. CONTRACT NOTE: the first trade line gives type, name, quantity, price and currency;
        # the execution line gives the date
        if kind == "contract_note":
            execution = SOURCE_B_EXECUTION.search(line)
            if execution:
                data['date'] = _b_date(execution.group(1))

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

        # 3. CORPORATE ACTION: name, then the credit line (value date, per share, quantity) and the total after taxes
        if kind == "corporate_action":
            name = re.search(r"Entitled security\s+(.*)", line)
            if name:
                data['security_name'] = name.group(1).strip().replace(" ", "_")

            credit = SOURCE_B_CREDIT.search(line)
            if credit:
                data['type'] = "dividend"
                dates = SOURCE_B_CREDIT_DATES.search(line)
                if dates:
                    data['date'] = _b_date(dates.group(2) or dates.group(1))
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
    (e.g. a split). A trade without an execution date or a dividend without a value date is a problem too,
    as the record would then carry the file name's date. Amounts in different currencies are not compared;
    quantity x price may differ from the amount by 1 %, because the document rounds the printed price."""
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
        if not any(SOURCE_B_EXECUTION.search(line) for line in lines):
            problems.append("execution date not found")
        amount, amount_currency = _b_number(trade.group(6)), trade.group(7)
        if trade.group(5) == amount_currency and differs(quantity * price, amount, 0.01):
            problems.append(f"quantity x price = {quantity * price:.2f}, but the amount is {amount:.2f}")
        label, settled, settled_currency = final[-1].group(1), _b_number(final[-1].group(2)), final[-1].group(3)
        expected = amount + fees_and_taxes if record_type == "buy" else amount - fees_and_taxes
        if amount_currency == settled_currency and differs(expected, settled):
            sign = "+" if record_type == "buy" else "-"
            problems.append(f"amount {sign} fees and taxes = {expected:.2f}, but {label} is {settled:.2f}")
    else:
        credit_line = next((line for line in lines if SOURCE_B_CREDIT.search(line)), None)
        if credit_line is None:
            return ["dividend line not found"]
        credit = SOURCE_B_CREDIT.search(credit_line)
        if not SOURCE_B_CREDIT_DATES.search(credit_line):
            problems.append("value date not found")
        gross, gross_currency = _b_number(credit.group(4)), credit.group(5)
        if credit.group(2) == gross_currency and differs(quantity * price, gross, 0.01):
            problems.append(f"amount per share x quantity = {quantity * price:.2f}, but the gross amount is {gross:.2f}")
        net = float(record['dividend_after_taxes'])
        net_currency = final[-1].group(3) if final else gross_currency
        if gross_currency == net_currency and differs(gross - fees_and_taxes, net):
            problems.append(f"gross amount - taxes = {gross - fees_and_taxes:.2f}, but Total is {net:.2f}")
    return problems
