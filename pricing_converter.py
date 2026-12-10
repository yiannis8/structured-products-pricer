from __future__ import annotations

import calendar
import csv
import io
import re
from html import unescape
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

import QuantLib as ql
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from trade_mapper import (
    ALIASES, EMAIL_COLUMNS, _canonical_values, _clean_value, _decode_csv_text,
    _excel_cell_value, _frequency, _normalise_label, _parse_csv_text, _parse_date, _split_values,
    map_trade,
)

MAREX = [column for column in EMAIL_COLUMNS if column not in {"Strike Date", "Basket Type"}]
MAREX.insert(MAREX.index("Reoffer / Upfront (%)"), "Capital Protected Level (%)")
JS = [
    "Trade name", "Bid", "LV Mid", "Model Mid", "Barrier Shifts", "Hedge Costs",
    "Sales Credits", "Direction", "Size", "Assets", "Basket Type", "Maturity Date",
    "Currency", "Reference Date", "Reference Level", "KO Barrier", "Coupon Barrier",
    "KI Barrier", "KI Monitoring Type", "Put Type", "Put Strike", "Is Put Leveraged",
    "Memory", "Coupons per observation", "Coupon Dates", "KO Dates", "Settlement Offset",
    "Counterparty id", "Funding Type", "Swap Benchmark", "Swap Spread", "Issue Date",
    "Swap Pay Dates", "Swap Lookback", "Swap Observation Shift", "Swap Day Count Fraction",
]
EXTRA = [
    "Strike Date", "Direction", "Basket Type", "Trade name", "Issue Date",
    "Settlement Offset", "Swap payment frequency (m)", "Payment lag (business days)",
    "Swap Lookback", "Swap Observation Shift", "Swap Day Count Fraction",
    "Schedule start date", "Autocall at maturity (Yes/No)", "Swap Pay Dates", "Autocall observation interval (m)",
]
SOURCE_INFO = ["Status", "Warnings", "Error Message", "Reference ID"]
SOURCE_TERMS = ["Stretch (bd)", "Strike Forward (bd)", "Memory Autocall", "One Star Level",
                "Final Observation Date", "Maturity Date", "Bloomberg Ticker 6"]
PASTE_COLUMNS = MAREX + EXTRA + SOURCE_TERMS + SOURCE_INFO
FUNDING_DEFAULTS = {"Settlement Offset": "5", "Payment lag (business days)": "5", "Swap Lookback": "5"}
FREQUENCIES = {1: "Monthly", 2: "Bi Monthly", 3: "Quarterly", 6: "Semi Annually", 12: "Annually"}
CALENDARS = {
    "USD": lambda: ql.UnitedStates(ql.UnitedStates.Settlement),
    "EUR": ql.TARGET, "GBP": ql.UnitedKingdom, "CHF": ql.Switzerland,
    "JPY": ql.Japan, "CAD": ql.Canada, "AUD": ql.Australia, "KRW": ql.SouthKorea,
}
RAW_ALIASES = {
    "size": "Size", "assets": "Assets", "maturity_date": "Maturity Date",
    "currency": "Currency", "reference_date": "Reference Date", "ko_barrier": "KO Barrier",
    "coupon_barrier": "Coupon Barrier", "ki_barrier": "KI Barrier", "ki_monitoring": "KI Monitoring Type",
    "put_type": "Put Type", "put_strike": "Put Strike", "memory": "Memory", "coupons": "Coupons per observation",
    "coupon_dates": "Coupon Dates", "ko_dates": "KO Dates", "funding_type": "Funding Type",
    "swap_benchmark": "Swap Benchmark", "swap_spread": "Swap Spread", "issue_date": "Issue Date",
    "direction": "Direction",
}
KNOWN = {_normalise_label(f) for f in MAREX + JS + EXTRA + ["Trade ID", "Put Leverage"]}
KNOWN.update(_normalise_label(a) for aliases in ALIASES.values() for a in aliases)


def read_input(raw, filename):
    if Path(filename).suffix.lower() in {".xlsx", ".xlsm"}:
        book = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        try:
            visible = [s for s in book.worksheets if s.sheet_state == "visible"]
            if not visible:
                raise ValueError("The workbook has no visible worksheet.")
            sheet = next((s for s in visible if s.title in ("Autocall Converter", "Jane Street Format")), visible[0])
            rows = [
                [_clean_value(_excel_cell_value(c)) for c in row] for row in sheet.iter_rows()
            ]
        finally:
            book.close()
    else:
        rows = _parse_csv_text(_decode_csv_text(raw), "\t" if filename.endswith(".tsv") else None)
    rows = [[v.strip() for v in row] for row in rows if any(v.strip() for v in row)]
    if not rows:
        raise ValueError("The file is empty.")
    # A Marex table may have a title and a button above the header. Field/value
    # files start at the first row, including any unfamiliar source fields.
    table_header = next((i for i, row in enumerate(rows)
                         if sum(_normalise_label(v) in KNOWN for v in row) >= 2), None)
    across = table_header is not None and (
        table_header == 0 or not any(_normalise_label(r[0]) in KNOWN for r in rows[:table_header])
    )
    if across:
        rows = rows[table_header:]
    header = rows[0]
    records = []

    def record(labels, values):
        if len(values) > len(labels) and any(values[len(labels):]):
            raise ValueError("A row has more values than headings. Check the delimiter and quote comma-separated lists.")
        result = {}
        seen = set()
        for label, value in zip(labels, values):
            norm = _normalise_label(label)
            if not norm and value:
                raise ValueError("A populated field has no heading.")
            if norm and norm in seen:
                raise ValueError(f"Duplicate source field: {label}")
            if norm:
                seen.add(norm)
                result[label] = value
        if any(result.values()):
            records.append(result)

    if across:
        for row in rows[1:]:
            record(header, row + [""] * max(0, len(header) - len(row)))
    else:
        width = max(map(len, rows))
        labels = [row[0] for row in rows]
        if not labels[0]:
            labels[0] = "Trade name"
        for i in range(1, width):
            record(labels, [row[i] if len(row) > i else "" for row in rows])
    if not records:
        raise ValueError("No populated trades were found.")
    keys = {_normalise_label(k) for k in records[0]}
    if not keys.intersection(KNOWN):
        raise ValueError("No recognised trade fields were found.")
    marex = bool(keys.intersection(_normalise_label(k) for k in
                                  ["Bloomberg Ticker 1", "Tenor (m)", "Autocall (Yes/No)"]))
    return ("Marex" if marex else "Pricer"), records


def field_label(key):
    label = _normalise_label(key)
    return "swap observation shift" if label == "swap observations shift" else label


def project(source, columns):
    lookup = {}
    for key, value in source.items():
        label = field_label(key)
        if label in lookup and lookup[label] and value and lookup[label] != value:
            raise ValueError(f"Conflicting values for {key}.")
        if value or label not in lookup:
            lookup[label] = value
    return {k: lookup.get(_normalise_label(k), "") for k in columns}


def decimal_value(value, field):
    v = str(value).strip().removesuffix("%").strip()
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", v):
        raise ValueError(f"{field} requires a number in percentage points or the stated units.")
    try:
        return Decimal(v)
    except InvalidOperation:
        raise ValueError(f"Invalid number for {field}.") from None


def plain(value):
    return format(value, "f").rstrip("0").rstrip(".") if "." in format(value, "f") else format(value, "f")


def percent(value, field):
    return plain(decimal_value(value, field)) + "%"


def integer(value, field, minimum=0):
    if str(value).strip().endswith("%"):
        raise ValueError(f"{field} requires a whole number.")
    n = decimal_value(value, field)
    if n != int(n) or n < minimum:
        raise ValueError(f"{field} requires a whole number of at least {minimum}.")
    return int(n)


def frequency(value):
    token = re.sub(r"[\s_-]", "", value.lower())
    for months, names in {1: ("monthly", "m"), 2: ("bimonthly",), 3: ("quarterly", "q"),
                          6: ("semiannually", "semiannual", "halfyearly"),
                          12: ("annually", "annual", "yearly")}.items():
        if token in (*names, str(months), f"{months}m"):
            return months
    raise ValueError("Choose monthly, quarterly, semi-annual or annual frequency.")


def day(value, field):
    parsed = _parse_date(value)
    if not parsed:
        raise ValueError(f"Enter {field} as YYYY-MM-DD or DD-Mon-YY.")
    return parsed.date()


def date_text(value):
    return value.strftime("%d-%b-%y")


def shift_months(start, months):
    index = start.month - 1 + months
    year, month = start.year + index // 12, index % 12 + 1
    return date(year, month, min(start.day, calendar.monthrange(year, month)[1]))


def business_date(value, cal, lag=0):
    d = ql.Date(value.day, value.month, value.year)
    adjusted = cal.adjust(d, ql.ModifiedFollowing)
    return cal.advance(adjusted, lag, ql.Days).to_date() if lag else adjusted.to_date()


def is_barrier_schedule(value):
    return "/" in value or "," in value


def barrier_levels(value, field):
    try:
        numbers = [decimal_value(part, field) for part in re.split(r"[/,]", value)]
    except ValueError as error:
        raise ValueError(f"{field}: enter a signed step such as -5 or a level schedule such as 100/95/90.") from error
    if min(numbers) < 0:
        raise ValueError(f"{field} schedule contains a negative barrier.")
    return numbers


def normalise_barrier_step(value, field):
    value = value.strip().replace("\u2212", "-")
    if value.casefold() in {"", "-", "\u2013", "\u2014", "na", "n/a", "none", "no"}:
        return ""
    if is_barrier_schedule(value):
        # These Marex instructions have meaning beyond a sequence of percentages.
        if "/" in value and any(s.lower() == "none" or "(" in s for s in value.split("/")):
            if all(re.fullmatch(r"(?:none|\d+(?:\.\d+)?(?:\(L\d+(?:\.\d+)?\))?)", s, re.I)
                   for s in value.split("/")):
                return value
        return "/".join(plain(n) for n in barrier_levels(value, field))
    return plain(decimal_value(value, field))


def levels(trigger, step, count, field):
    step_schedule = is_barrier_schedule(step)
    raw = step if step_schedule else trigger
    if is_barrier_schedule(raw):
        if "(" in raw or "none" in raw.casefold():
            raise ValueError(f"{field} contains a qualified Marex observation. The Hedge Fund layout needs explicit observation dates and payoff terms.")
        numbers = barrier_levels(raw, field)
        if len(numbers) != count:
            raise ValueError(f"{field} has {len(numbers)} levels for {count} observations.")
        if not step_schedule and step:
            raise ValueError(f"Supply one explicit schedule or one step for {field}.")
        return ", ".join(plain(n) + "%" for n in numbers)
    base = decimal_value(trigger, field)
    delta = decimal_value(step or "0", field)
    if min(base, base + delta * (count - 1)) < 0:
        raise ValueError(f"{field} schedule contains a negative barrier.")
    if not delta:
        return plain(base) + "%"
    return ", ".join(plain(base + i * delta) + "%" for i in range(count))


def notional(value):
    if re.fullmatch(r"\d+(?:\.\d+)?[eE]\+?\d{1,2}", value):
        value = plain(Decimal(value))
    if not re.fullmatch(r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", value) or Decimal(value.replace(",", "")) <= 0:
        raise ValueError("Enter a positive size, for example 1000000.")
    return value.replace(",", "")


def require(row, *fields):
    missing = [k for k in fields if not row.get(k, "").strip()]
    if missing:
        raise ValueError("Complete " + ", ".join(missing) + ".")


def yes_no(value, field):
    if value.lower() in ("true", "yes", "y", "1"):
        return True
    if value.lower() in ("false", "no", "n", "0"):
        return False
    raise ValueError(f"Choose Yes or No for {field}.")


def restore_missing_ticker_cells(headers, values):
    """Restore a collapsed trailing ticker only when the nearby values identify the gap."""
    labels = [field_label(k) for k in headers]
    gap = len(headers) - len(values)
    anchors = [field_label(k) for k in ("Reoffer / Upfront (%)", "Tenor (m)", "Autocall (Yes/No)")]
    if gap <= 0 or not all(k in labels for k in anchors):
        return values
    upfront, tenor, call = (labels.index(k) for k in anchors)
    if all(i < len(values) for i in (upfront, tenor, call)) and (
            values[tenor].isdigit() and values[call].casefold() in ("yes", "no", "callable")
            and not any(re.fullmatch(r"[-+]?\d*\.\d+%?", v) for k, v in zip(labels, values)
                        if k.startswith("bloomberg ticker "))):
        return values
    candidates = []
    for pos in range(len(headers) - gap + 1):
        if not all(re.fullmatch(r"bloomberg ticker [2-6]", k) for k in labels[pos:pos + gap]):
            continue
        candidate = values[:pos] + [""] * gap + values[pos:]
        if (re.fullmatch(r"(?:[+-]\d+(?:\.\d+)?|\d*\.\d+)%?", candidate[upfront])
                and candidate[tenor].isdigit() and candidate[call].casefold() in ("yes", "no", "callable")
                and all(not candidate[i] or not re.fullmatch(r"[-+]?\d*\.\d+%?", candidate[i])
                        for i,k in enumerate(labels) if k.startswith("bloomberg ticker "))
                and not any(candidate[i] and k.startswith("bloomberg ticker ") and k > min(labels[pos:pos+gap])
                            for i,k in enumerate(labels))):
            candidates.append(candidate)
    if len(candidates) == 1:
        return candidates[0]
    return values


def unpack_email_cells(text):
    """Decode a rich-text list where each value follows an empty Markdown table.

    Each extra column in a separator represents an empty source cell before
    the following value. Blank paragraphs are only formatting in this layout.
    """
    lines = [unescape(line).strip() for line in text.splitlines() if line.strip()]
    if len(lines) < 3 or not re.fullmatch(r"\|[\s|]*\|", lines[0]):
        return text
    cells = []
    i = 0
    while i < len(lines):
        marker = lines[i]
        if (i + 1 >= len(lines) or not re.fullmatch(r"\|[\s|]*\|", marker)
                or not re.fullmatch(r"\|(?:\s*:?-+:?\s*\|)+", lines[i + 1])
                or marker.count("|") != lines[i + 1].count("|")):
            raise ValueError("The copied table has an incomplete cell separator. Copy its headings and values together.")
        width = marker.count("|") - 1
        i += 2
        if i == len(lines) or re.fullmatch(r"\|[\s|]*\|", lines[i]):
            cells.extend([""] * width)
            continue
        value = lines[i]
        if value.startswith("**") and value.endswith("**"):
            value = value[2:-2].strip()
        cells.extend([""] * (width - 1))
        cells.append(value)
        i += 1
    return "\n".join(cells)


def marex_paste_records(text, *, workbook_row=True):
    """Resolve source headings before converting any payoff values."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\xa0", " ").replace("\u202f", " ").lstrip("\n")
    if not text.strip():
        raise ValueError("Paste the structure from Excel first.")
    if text.lstrip().startswith("|"):
        text = unpack_email_cells(text)
    cells = None
    known = {field_label(k) for k in PASTE_COLUMNS}
    if "\t" not in text and "\n" in text and field_label(text.splitlines()[0]) in known:
        # Some email tables copy as a run of headings followed by one value per line.
        lines = [line.strip() for line in text.split("\n")]
        split = next((i for i, line in enumerate(lines) if field_label(line) not in known), len(lines))
        headers, values = lines[:split], lines[split:]
        if len(values) > len(headers) and not any(values[len(headers):]):
            values = values[:len(headers)]
        if len(values) < len(headers):
            values = restore_missing_ticker_cells(headers, values)
        if len(headers) != len(values):
            raise ValueError("The headings and values do not line up. Copy Excel cells with their empty cells included.")
        cells = [headers, values]
    elif "\t" in text:
        cells = [r for r in csv.reader(io.StringIO(text, newline=""), delimiter="\t") if any(v.strip() for v in r)]
        if len(cells) == 1:
            if not workbook_row:
                raise ValueError("Include the column headings with your trade, or enter values in the workbook example.")
            if len(cells[0]) != len(MAREX):
                raise ValueError("For a row without headings, copy all 28 cells from A to AB, including blanks.")
            cells.insert(0, MAREX)
        elif len(cells) == 2 and sum(field_label(k) in known for k in cells[0]) >= 2:
            headers, values = cells
            while headers and not headers[-1].strip():
                headers.pop()
            while values and not values[-1].strip():
                values.pop()
            cells[1] = restore_missing_ticker_cells(headers, values)
    if cells is not None:
        buf = io.StringIO(newline="")
        csv.writer(buf, delimiter="\t").writerows(cells)
        text = buf.getvalue()
    kind, records = read_input(text.encode(), "paste.tsv" if "\t" in text else "paste.csv")
    if kind != "Marex":
        raise ValueError("Paste one Marex structure from the Autocall Converter sheet.")
    return records


def parse_marex_paste(text):
    records = marex_paste_records(text)
    if len(records) != 1:
        raise ValueError("Paste one Marex structure at a time.")
    return marex_paste_record(records[0])


def marex_paste_record(source):
    supported = {field_label(k) for k in PASTE_COLUMNS}
    unknown = [k for k, v in source.items() if v and field_label(k) not in supported]
    if unknown:
        raise ValueError("Unrecognised populated columns: " + ", ".join(unknown))
    row = project(source, PASTE_COLUMNS)
    require(row, "Structure", "Format", "Currency", "Frequency", "Coupon Type")
    if row["Frequency"].casefold() == "in fine":
        row["Frequency"] = "In Fine"
    else:
        row["Frequency"] = FREQUENCIES[frequency(row["Frequency"])]
    if field_label(row["Barrier Type"]) == "daily on close":
        row["Barrier Type"] = "Daily On Close"
    if row["First Observation in (m)"].casefold() == "no delay":
        row["First Observation in (m)"] = row["Tenor (m)"] if row["Frequency"] == "In Fine" else str(frequency(row["Frequency"]))
    for field, options in {
        "Structure": ["Autocallable & BRC", "BRC", "Autocallable", "FCN/ELN", "ELN/FCN"],
        "Currency": list(CALENDARS), "Format": ["Swap", "Option"],
        "Coupon Type": ["Conditional", "Fixed", "Guaranteed", "None"],
        "Barrier Type": ["European", "Continuous", "Daily", "Daily On Close", "American", "None"],
        "Basket Type": ["Worst-of", "Equally Weighted", "Best-of", "Mono"],
        "Swap Observation Shift": ["With", "Without"], "Swap Day Count Fraction": ["ACT/360", "ACT/365"],
        "Direction": ["Marex receives", "Marex pays"],
    }.items():
        if row[field]:
            matches = {field_label(option): option for option in options}
            if field_label(row[field]) not in matches:
                raise ValueError(f"Unsupported {field}: {row[field]}.")
            row[field] = matches[field_label(row[field])]
    for field in ("Autocall (Yes/No)", "Memory", "Autocall at maturity (Yes/No)"):
        if row[field]:
            if field == "Autocall (Yes/No)" and row[field].casefold() == "callable":
                row[field] = "Callable"
                continue
            row[field] = "Yes" if yes_no(row[field], field) else "No"
    if row["Size"]:
        row["Size"] = notional(row["Size"])
    for field in ("Tenor (m)", "First Observation in (m)", "Swap payment frequency (m)", "Autocall observation interval (m)",
                  "Settlement Offset", "Payment lag (business days)", "Swap Lookback"):
        if row[field]:
            minimum = 0 if field in FUNDING_DEFAULTS else 1
            row[field] = str(integer(row[field], field, minimum))
    for field in ("Strike Date", "Issue Date", "Schedule start date"):
        if row[field]:
            row[field] = day(row[field], field).isoformat()
    for field in ("Coupon p.a. (%)", "Coupon Trigger Level (%)", "Autocall Trigger Level (%)",
                  "Reoffer / Upfront (%)", "Barrier Level", "Strike Level (%)",
                  "Downside Leverage (%)", "Capital Protected Level (%)", "Issuer / Spread"):
        value = row[field]
        if field == "Coupon p.a. (%)" and value.lower() == "solve":
            row[field] = "Solve"
        elif value:
            if field == "Issuer / Spread" and re.fullmatch(r"[A-Za-z][A-Za-z0-9 &().,'-]*", value):
                continue
            n = decimal_value(value, field)
            if field == "Issuer / Spread" and value.endswith("%"):
                n *= 100
            if field == "Strike Level (%)" and n < 0:
                raise ValueError("Put strike must be positive.")
            row[field] = plain(n)
    for field in ("Autocall Step Down/Up (%)", "Coupon Step Down/Up (%)"):
        row[field] = normalise_barrier_step(row[field], field)
    schedule = row["Autocall Step Down/Up (%)"]
    period = int(row["Tenor (m)"] or 0) if row["Frequency"] == "In Fine" else frequency(row["Frequency"])
    ko_interval = int(row["Autocall observation interval (m)"] or period)
    first = int(row["First Observation in (m)"] or ko_interval)
    if (is_barrier_schedule(schedule) and "(" not in schedule and "none" not in schedule.casefold()
            and row["Autocall (Yes/No)"] == "Yes"
            and ko_interval > 0 and int(row["Tenor (m)"] or 0) == first + (len(schedule.split("/")) - 1) * ko_interval
            and row["Autocall at maturity (Yes/No)"] != "No"):
        row["First Observation in (m)"] = str(first)
        row["Autocall at maturity (Yes/No)"] = "Yes"
    return row


def coupon_per_period(annual, months):
    rate = decimal_value(annual, "Coupon p.a.")
    return plain(round(rate * months / 12, 10)) + "%"


def check_source_terms(row):
    missing = []
    for field in SOURCE_TERMS:
        value = row.get(field, "").strip()
        if not value or (field == "Memory Autocall" and value.lower() == "no"):
            continue
        if field in ("Stretch (bd)", "Strike Forward (bd)") and decimal_value(value, field) == 0:
            continue
        missing.append(f"{field} = {value}")
    if missing:
        raise ValueError("The export layout cannot carry these source terms: " + ", ".join(missing) + ".")


def to_jane_street(row, spread_unit):
    check_source_terms(row)
    r = project(row, MAREX + EXTRA)
    for field, value in FUNDING_DEFAULTS.items():
        if not r[field]:
            r[field] = value
    require(r, "Structure", "Format", "Currency", "Size", "Bloomberg Ticker 1", "Strike Date",
            "Tenor (m)", "Frequency", "Autocall (Yes/No)", "Coupon Type", "Barrier Type", "Settlement Offset")
    ccy = r["Currency"].upper()
    if ccy not in CALENDARS:
        raise ValueError(f"No settlement calendar configured for {ccy}. Use explicit pricer dates.")
    cal = CALENDARS[ccy]()
    start = business_date(day(r["Strike Date"], "Strike Date"), cal)
    tenor = integer(r["Tenor (m)"], "Tenor", 1)
    if tenor > 600:
        raise ValueError("The schedule preview supports up to 600 months.")
    period = tenor if r["Frequency"] == "In Fine" else frequency(r["Frequency"])
    anchor = day(r["Schedule start date"], "Schedule start date") if r["Schedule start date"] else start

    def observe(month):
        return business_date(shift_months(anchor, month), cal)

    end = observe(tenor)
    assets = [r[f"Bloomberg Ticker {i}"] for i in range(1, 6) if r[f"Bloomberg Ticker {i}"]]
    basket = r["Basket Type"] or ("Mono" if len(assets) == 1 else "")
    if len(assets) == 1 and basket.lower() in ("worst-of", "best-of", "equally weighted"):
        basket = "Mono"
    if basket.lower() not in ("mono", "worst-of", "best-of", "equally weighted") or ((basket.lower() == "mono") != (len(assets) == 1)):
        raise ValueError("Choose a basket type matching the number of assets (Mono, Worst-of, Best-of or Equally Weighted).")
    upfront = r["Reoffer / Upfront (%)"]
    direction = r["Direction"]
    if not direction and upfront:
        direction = "Marex pays" if decimal_value(upfront, "Reoffer / Upfront") >= 0 else "Marex receives"
    if direction.lower() not in ("marex pays", "marex receives"):
        raise ValueError("Enter Marex pays or Marex receives as Direction, or supply a signed upfront.")
    out = dict.fromkeys(JS, "")
    name = f"{r['Structure']}_{basket}_{ccy}_{tenor}M".replace("&", "and").replace("-", "_").replace(" ", "_")
    out.update({"Trade name": r["Trade name"] or name, "Bid": percent(upfront, "Reoffer / Upfront") if upfront else "",
                "Direction": direction, "Size": notional(r["Size"]), "Assets": ", ".join(assets),
                "Basket Type": basket, "Currency": ccy, "Reference Date": date_text(start),
                "Maturity Date": date_text(end), "Reference Level": "[" + ",".join(["'close'"] * len(assets)) + "]",
                "Settlement Offset": str(integer(r["Settlement Offset"], "Settlement offset"))})
    if r["Autocall (Yes/No)"] == "Callable":
        raise ValueError("The Hedge Fund layout has no issuer-callable exercise field.")
    if yes_no(r["Autocall (Yes/No)"], "Autocall"):
        first = integer(r["First Observation in (m)"], "First observation", 1)
        interval = integer(r["Autocall observation interval (m)"] or str(period), "Autocall observation interval", 1)
        include_final = yes_no(r["Autocall at maturity (Yes/No)"] or "No", "Autocall at maturity")
        if include_final and (tenor - first) % interval:
            raise ValueError("Maturity falls outside the regular autocall schedule. Supply explicit pricer dates.")
        obs = range(first, tenor + int(include_final), interval)
        if not obs:
            raise ValueError("First autocall observation falls outside the selected schedule.")
        step = r["Autocall Step Down/Up (%)"]
        if is_barrier_schedule(step) and "(" not in step and "none" not in step.casefold():
            count = len(re.split(r"[/,]", step))
            if count != len(obs) and count > 1 and tenor > first and (tenor - first) % (count - 1) == 0:
                candidate = (tenor - first) // (count - 1)
                raise ValueError(f"The schedule has {count} autocall levels for {len(obs)} observations. "
                                 f"An interval of {candidate} months from month {first} through maturity fits these levels. "
                                 "Confirm the interval and maturity call against the payoff.")
        out["KO Barrier"] = levels(r["Autocall Trigger Level (%)"], r["Autocall Step Down/Up (%)"], len(obs), "Autocall trigger")
        out["KO Dates"] = ", ".join(date_text(observe(m)) for m in obs)
    else:
        if any(r[k] for k in ("Autocall Trigger Level (%)", "Autocall Step Down/Up (%)", "First Observation in (m)")):
            raise ValueError("Clear the autocall terms or enable Autocall.")
        out["KO Barrier"] = "NA"

    coupon = r["Coupon Type"].lower()
    if coupon not in ("fixed", "guaranteed", "conditional", "none"):
        raise ValueError("Choose Fixed, Guaranteed, Conditional or None as coupon type.")
    if coupon == "none":
        if r["Memory"] and yes_no(r["Memory"], "Memory"):
            raise ValueError("A memory coupon needs a coupon leg.")
        if any(r[k] for k in ("Coupon p.a. (%)", "Coupon Trigger Level (%)", "Coupon Step Down/Up (%)")):
            raise ValueError("Clear coupon terms or select the applicable coupon type.")
        out.update({"Coupons per observation": "NA", "Coupon Barrier": "NA", "Memory": "FALSE"})
    else:
        if tenor % period:
            raise ValueError("The final coupon is a stub. Use explicit dates and coupon amounts from the pricer.")
        annual = r["Coupon p.a. (%)"]
        if coupon == "conditional":
            out["Coupon Barrier"] = levels(r["Coupon Trigger Level (%)"], r["Coupon Step Down/Up (%)"], tenor // period, "Coupon trigger")
        else:
            if r["Coupon Step Down/Up (%)"] or decimal_value(r["Coupon Trigger Level (%)"] or "0", "Coupon trigger") != 0:
                raise ValueError("A non-zero coupon barrier requires a conditional coupon.")
            out["Coupon Barrier"] = "0%" if coupon == "guaranteed" else "NA"
        out["Coupons per observation"] = "NA" if annual.lower() == "solve" else coupon_per_period(annual, period)
        out["Coupon Dates"] = ", ".join(date_text(observe(m)) for m in range(period, tenor + 1, period))
        out["Memory"] = "TRUE" if yes_no(r["Memory"] or ("No" if coupon != "conditional" else ""), "Memory") else "FALSE"

    barrier = r["Barrier Type"].lower()
    if barrier not in ("none", "daily", "daily on close", "european", "continuous", "american"):
        raise ValueError("Enter the KI monitoring convention or None.")
    if r["Capital Protected Level (%)"]:
        raise ValueError("Jane Street has no capital-protection field in this layout. Use agreed explicit payoff terms.")
    strike = r["Strike Level (%)"]
    if not strike and (barrier != "none" or r["Downside Leverage (%)"] or "brc" in r["Structure"].lower()):
        raise ValueError("Enter Put Strike for the downside leg.")
    if barrier == "none" and r["Barrier Level"]:
        raise ValueError("Clear Barrier Level or select KI monitoring.")
    out["KI Barrier"] = "NA" if barrier == "none" else percent(r["Barrier Level"], "Barrier Level")
    out["KI Monitoring Type"] = "NA" if barrier == "none" else r["Barrier Type"].title()
    out["Put Type"] = ("VANILLA_PUT" if barrier == "none" else "KI_PUT") if strike else "NA"
    out["Put Strike"] = percent(strike, "Put Strike") if strike else "NA"
    out["Is Put Leveraged"] = "FALSE"
    if strike:
        leverage = decimal_value(r["Downside Leverage (%)"], "Downside Leverage")
        strike_number = decimal_value(strike, "Put Strike")
        if strike_number <= 0 or leverage <= 0:
            raise ValueError("Put strike and leverage must be positive.")
        if leverage != 100:
            if abs(leverage - 10000 / strike_number) > Decimal("0.01"):
                raise ValueError("The Jane Street leverage flag can only represent 100% or reciprocal-strike leverage.")
            out["Is Put Leveraged"] = "TRUE"

    funding = r["Format"].title()
    if funding not in ("Swap", "Option"):
        raise ValueError("Choose Swap or Option as Format.")
    if funding == "Option" and (r["Rates Curve Index"] or r["Issuer / Spread"]):
        raise ValueError("Clear the swap benchmark and spread for an option, or choose Swap.")
    out["Funding Type"] = funding
    if r["Issue Date"]:
        out["Issue Date"] = date_text(day(r["Issue Date"], "Issue Date"))
    if funding == "Swap":
        require(r, "Issue Date", "Rates Curve Index", "Issuer / Spread", "Swap Lookback", "Swap Observation Shift", "Swap Day Count Fraction")
        if r["Swap Observation Shift"].lower() not in ("with", "without"):
            raise ValueError("Use With or Without for Swap Observation Shift.")
        if r["Swap Pay Dates"]:
            pay_dates = ", ".join(date_text(day(v, "Swap Pay Dates")) for v in _split_values(r["Swap Pay Dates"]))
        else:
            gap = integer(r["Swap payment frequency (m)"] or str(period), "Swap payment frequency", 1)
            lag = integer(r["Payment lag (business days)"], "Payment lag")
            payment_months = [*range(gap, tenor, gap), tenor]
            pay_dates = ", ".join(date_text(business_date(observe(m), cal, lag)) for m in payment_months)
        if re.match(r"[A-Za-z]", r["Issuer / Spread"]):
            raise ValueError("Enter a numeric swap spread in basis points for the Hedge Fund export. The paste supplies an issuer name.")
        spread = decimal_value(r["Issuer / Spread"], "Issuer / Spread")
        if spread_unit == "Basis points" and not r["Issuer / Spread"].endswith("%"):
            spread /= 100
        out.update({"Swap Benchmark": r["Rates Curve Index"].upper(), "Swap Spread": plain(spread) + "%",
                    "Swap Pay Dates": pay_dates,
                    "Swap Lookback": str(integer(r["Swap Lookback"], "Swap Lookback")),
                    "Swap Observation Shift": r["Swap Observation Shift"], "Swap Day Count Fraction": r["Swap Day Count Fraction"]})
    return out

class CouponFrequencyRequired(ValueError):
    """An annual rate needs a payment frequency before it can be exported."""


def pricer_to_js(source, spread_unit):
    fields = project(source, JS)
    canonical, _ = _canonical_values(source)
    for key, target in RAW_ALIASES.items():
        if not fields[target]:
            fields[target] = canonical.get(key, "")
    fields["Trade name"] = fields["Trade name"] or project(source, ["Trade ID"])["Trade ID"]
    notes = []
    default_fields = ["Settlement Offset"]
    if fields["Funding Type"].lower() == "swap":
        default_fields.append("Swap Lookback")
    for field in default_fields:
        if not fields[field]:
            fields[field] = FUNDING_DEFAULTS[field]
            notes.append(f"{field} defaults to {fields[field]} business days.")
    annual = canonical.get("coupon_pa", "")
    derive_coupon = bool(_split_values(annual)) and not _split_values(fields["Coupons per observation"])
    if derive_coupon and annual.lower() == "solve":
        fields["Coupons per observation"] = "NA"
    elif derive_coupon:
        period = project(source, ["Frequency"])["Frequency"]
        if period:
            months = frequency(period)
        else:
            dates = [day(v, "Coupon Dates") for v in _split_values(fields["Coupon Dates"])]
            gaps = {(b.year - a.year) * 12 + b.month - a.month for a, b in zip(dates, dates[1:])}
            if len(gaps) != 1 or not gaps.issubset(FREQUENCIES):
                raise CouponFrequencyRequired("Choose the coupon frequency for the annual rate.")
            months = gaps.pop()
        fields["Coupons per observation"] = coupon_per_period(annual, months)
    assets = _split_values(fields["Assets"])
    if len(assets) == 1 and not fields["Basket Type"]:
        fields["Basket Type"] = "Mono"
    if assets and not fields["Reference Level"]:
        fields["Reference Level"] = "[" + ",".join(["'close'"] * len(assets)) + "]"
        notes.append("Reference levels default to the close for each asset. Check the fixing convention.")
    if fields["Put Type"].strip().lower() == "put":
        fields["Put Type"] = "KI_PUT" if _split_values(fields["KI Barrier"]) else "VANILLA_PUT"
    if _split_values(canonical.get("put_leverage", "")) and not fields["Is Put Leveraged"]:
        leverage = decimal_value(canonical["put_leverage"], "Put leverage")
        if leverage == 100:
            fields["Is Put Leveraged"] = "FALSE"
        else:
            strike = decimal_value(fields["Put Strike"], "Put Strike")
            if strike > 0 and abs(leverage - 10000 / strike) <= Decimal("0.01"):
                fields["Is Put Leveraged"] = "TRUE"
            else:
                notes.append("The source leverage cannot be represented by the reciprocal-strike flag. Confirm the payoff before export.")
    spread = fields["Swap Spread"]
    if _split_values(spread) and not spread.endswith("%"):
        n = decimal_value(spread, "Swap spread")
        fields["Swap Spread"] = plain(n / 100 if spread_unit == "Basis points" else n) + "%"
    mapped = {_normalise_label(k) for k in JS + ["Trade ID"]}
    mapped.update(_normalise_label(a) for key in RAW_ALIASES for a in ALIASES[key])
    if derive_coupon:
        mapped.update(field_label(k) for k in ["Frequency", *ALIASES["coupon_pa"]])
    extras = [k for k, v in source.items() if v and field_label(k) not in mapped]
    if extras:
        notes.append("Review fields without a direct Jane Street column: " + ", ".join(extras) + ".")
    return fields, notes


def pricer_to_marex(source, spread_unit):
    canonical, _ = _canonical_values(source)
    result = map_trade(source)
    fields = project(result.fields, MAREX)
    notes = [n for n in result.review_notes if "Agile" not in n]
    if canonical.get("size"):
        fields["Size"] = notional(canonical["size"])
    # The email convention chooses one of coupon and upfront. A pricing file can carry both.
    if _split_values(canonical.get("reoffer", "")):
        fields["Reoffer / Upfront (%)"] = plain(decimal_value(canonical["reoffer"], "Upfront / Bid"))
    spread = canonical.get("swap_spread", "")
    if _split_values(spread):
        value = decimal_value(spread, "Swap spread")
        if spread.endswith("%") and spread_unit == "Basis points":
            value *= 100
        fields["Issuer / Spread"] = plain(value)
    for key, field in (("put_strike", "Strike Level (%)"), ("put_leverage", "Downside Leverage (%)"),
                       ("coupon_pa", "Coupon p.a. (%)")):
        v = canonical.get(key, "")
        if _split_values(v):
            fields[field] = plain(decimal_value(v, field))
    source_js = project(source, JS)
    if not fields["Downside Leverage (%)"] and source_js["Is Put Leveraged"]:
        leveraged = yes_no(source_js["Is Put Leveraged"], "Is Put Leveraged")
        if leveraged and fields["Strike Level (%)"]:
            strike = decimal_value(fields["Strike Level (%)"], "Put Strike")
            if strike > 0:
                fields["Downside Leverage (%)"] = plain(round(10000 / strike, 8))
        elif not leveraged and fields["Strike Level (%)"]:
            fields["Downside Leverage (%)"] = "100"
    if len(_split_values(canonical.get("assets", ""))) > 5:
        raise ValueError("Marex has five ticker columns. This basket contains more than five assets.")
    fields["Capital Protected Level (%)"] = project(source, ["Capital Protected Level (%)"])["Capital Protected Level (%)"]
    if not fields["Frequency"] and canonical.get("coupon_dates"):
        fields["Frequency"] = _frequency(canonical["coupon_dates"])[0]
    coupons = _split_values(canonical.get("coupons", ""))
    if not coupons and not canonical.get("coupon_pa") and not _split_values(canonical.get("coupon_barrier", "")):
        fields["Coupon Type"] = "None"
    if len(set(coupons)) > 1:
        fields["Coupon p.a. (%)"] = ""
        notes.append("Coupon amounts vary. A single annual coupon cannot represent the source schedule.")
    if source_js["Direction"] or source_js["Bid"]:
        notes.append("Check the sign of Reoffer / Upfront against the source direction. Bid is copied with its source sign.")
    # A business-day roll across a month end should not shorten tenor by a month.
    # Compute month offsets from the reference date and flag non-monthly stubs.
    start = _parse_date(canonical.get("reference_date", ""))
    maturity = _parse_date(canonical.get("maturity_date", ""))
    issue = _parse_date(canonical.get("issue_date", ""))
    ccy = canonical.get("currency", "").upper()
    if start and maturity and issue and issue != start and ccy in CALENDARS:
        dates = {day(v, "Observation dates") for key in ("coupon_dates", "ko_dates")
                 for v in _split_values(canonical.get(key, ""))}
        dates.add(maturity.date())
        cal = CALENDARS[ccy]()

        def matches_roll(anchor):
            for obs in dates:
                months = (obs.year - anchor.year) * 12 + obs.month - anchor.month
                if months <= 0 or business_date(shift_months(anchor, months), cal) != obs:
                    return False
            return True

        if len(dates) >= 2 and matches_roll(issue.date()) and not matches_roll(start.date()):
            start = issue
            notes.append("Tenor and first observation use the issue-date roll, which matches the dated payoff schedule.")
    if start and maturity:
        months = (maturity.year - start.year) * 12 + maturity.month - start.month
        if months > 0 and abs((shift_months(start.date(), months) - maturity.date()).days) <= 7:
            fields["Tenor (m)"] = str(months)
        else:
            fields["Tenor (m)"] = ""
            notes.append("Maturity is off the monthly roll. Enter the agreed Marex tenor.")
    ko_dates = _split_values(canonical.get("ko_dates", ""))
    ko_levels = _split_values(canonical.get("ko_barrier", ""))
    if start and ko_dates:
        for i, item in enumerate(ko_dates):
            level = ko_levels[min(i, len(ko_levels) - 1)] if ko_levels else ""
            if level and decimal_value(level, "KO Barrier") > 200:
                continue
            first = day(item, "KO Dates")
            months = (first.year - start.year) * 12 + first.month - start.month
            if months > 0 and abs((shift_months(start.date(), months) - first).days) <= 7:
                fields["First Observation in (m)"] = str(months)
            else:
                fields["First Observation in (m)"] = ""
                notes.append("The first KO date is off the monthly roll. Confirm the first observation month.")
            break
    explicit = [k for k in ("Direction", "Basket Type", "Reference Date", "Maturity Date", "Coupon Dates",
                             "KO Dates", "Issue Date", "Swap Pay Dates") if source_js[k]]
    if explicit:
        notes.append("The Marex layout summarises or omits these source terms: " + ", ".join(explicit) + ".")
    unmapped = [k for k, v in result.unmapped_source_fields.items() if v and k not in explicit]
    if unmapped:
        notes.append("Review source fields without a direct Marex column: " + ", ".join(unmapped) + ".")
    return fields, notes


def validate_marex(row):
    require(row, "Structure", "Format", "Currency", "Size", "Bloomberg Ticker 1", "Tenor (m)")
    notional(row["Size"])
    integer(row["Tenor (m)"], "Tenor", 1)
    if not re.fullmatch(r"[A-Za-z]{3}", row["Currency"]):
        raise ValueError("Enter a three-letter currency code.")
    if row["Autocall (Yes/No)"] and row["Autocall (Yes/No)"] != "Callable":
        yes_no(row["Autocall (Yes/No)"], "Autocall")
    for field in ("Reoffer / Upfront (%)", "Capital Protected Level (%)", "Coupon p.a. (%)",
                  "Strike Level (%)", "Downside Leverage (%)", "Barrier Level"):
        if row[field]:
            decimal_value(row[field], field)


def validate_js(row):
    require(row, "Trade name", "Size", "Currency", "Direction", "Assets", "Reference Date",
            "Maturity Date", "Basket Type", "Funding Type", "Reference Level", "Settlement Offset")
    notional(row["Size"])
    if row["Direction"].lower() not in ("marex pays", "marex receives"):
        raise ValueError("Specify Direction from Marex's perspective (Marex pays or Marex receives).")
    start = day(row["Reference Date"], "Reference Date")
    end = day(row["Maturity Date"], "Maturity Date")
    if end <= start:
        raise ValueError("Maturity must follow the reference date.")
    integer(row["Settlement Offset"], "Settlement offset")
    if not re.fullmatch(r"[A-Za-z]{3}", row["Currency"]):
        raise ValueError("Enter a three-letter currency code.")
    if row["Funding Type"].lower() not in ("swap", "option"):
        raise ValueError("Enter Swap or Option as Funding Type.")
    if _split_values(row["KO Dates"]) and not _split_values(row["KO Barrier"]):
        raise ValueError("Supply a KO barrier for the observation dates.")
    if _split_values(row["KI Barrier"]):
        require(row, "KI Monitoring Type", "Put Type", "Put Strike")
        decimal_value(row["KI Barrier"], "KI Barrier")
    if _split_values(row["Put Strike"]):
        require(row, "Is Put Leveraged")
        yes_no(row["Is Put Leveraged"], "Is Put Leveraged")
    if _split_values(row["Put Type"]):
        if row["Put Type"].upper() not in ("KI_PUT", "VANILLA_PUT"):
            raise ValueError("Choose KI_PUT, VANILLA_PUT or NA as Put Type.")
        if not _split_values(row["Put Strike"]):
            raise ValueError("Supply a strike for the put leg.")
        if row["Put Type"].upper() == "KI_PUT" and not _split_values(row["KI Barrier"]):
            raise ValueError("Supply the knock-in level for KI_PUT.")
    if row["Funding Type"].lower() == "swap":
        require(row, "Swap Benchmark", "Swap Spread", "Issue Date", "Swap Pay Dates",
                "Swap Lookback", "Swap Observation Shift", "Swap Day Count Fraction")
    for key, dates_key in (("KO Barrier", "KO Dates"), ("Coupon Barrier", "Coupon Dates"),
                           ("Coupons per observation", "Coupon Dates")):
        dates = [day(v, dates_key) for v in _split_values(row[dates_key])]
        values = _split_values(row[key])
        if values and (not dates or len(values) not in (1, len(dates))):
            raise ValueError(f"Align {key} with {dates_key}.")
        if dates and (dates != sorted(set(dates)) or dates[0] <= start or dates[-1] > end):
            raise ValueError(f"Check the order and bounds of {dates_key}.")
        for v in values:
            decimal_value(v, key)
    issue = day(row["Issue Date"], "Issue Date") if row["Issue Date"] else None
    pays = [day(v, "Swap Pay Dates") for v in _split_values(row["Swap Pay Dates"])]
    if pays and issue and pays[0] < issue:
        raise ValueError("Swap pay dates must fall on or after the issue date.")
    if pays != sorted(set(pays)):
        raise ValueError("Swap pay dates must be in ascending order.")


def output_grid(records, target):
    if target == "Jane Street":
        return [[key, *(r[key] for r in records)] for key in JS]
    return [MAREX, *[[r[key] for key in MAREX] for r in records]]


def file_bytes(grid, target):
    csv_out = io.StringIO(newline="")
    csv.writer(csv_out).writerows(grid)
    book = Workbook()
    ws = book.active
    ws.title = "Jane Street Format" if target == "Jane Street" else "Autocall Converter"
    for i, row in enumerate(grid, 1):
        for j, value in enumerate(row, 1):
            cell = ws.cell(i, j, value)
            cell.data_type = "s"
            field = grid[i-1][0] if target == "Jane Street" else grid[0][j-1]
            is_value = (j > 1) if target == "Jane Street" else (i > 1)
            if is_value and field in ("Size", "Tenor (m)", "First Observation in (m)", "Settlement Offset", "Swap Lookback") and re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", value.replace(",", "")):
                cell.value = Decimal(value.replace(",", ""))
            elif is_value and field in ("Maturity Date", "Reference Date", "Issue Date") and value:
                cell.value = day(value, field)
                cell.number_format = "dd-mmm-yy"
            elif is_value and re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)%", value):
                cell.value = decimal_value(value, field) / 100
                fraction = value.rstrip("%").partition(".")[2]
                cell.number_format = "0" + ("." + "0" * len(fraction) if fraction else "") + "%"
            if (target == "Jane Street" and j == 1) or i == 1:
                cell.fill = PatternFill("solid", fgColor="153747")
                cell.font = Font(color="FFFFFF", bold=True)
    ws.freeze_panes = "B2" if target == "Jane Street" else "A2"
    for j, cells in enumerate(zip(*grid), 1):
        ws.column_dimensions[get_column_letter(j)].width = min(65, max(len(str(x)) for x in cells) + 3)
    excel = io.BytesIO()
    book.save(excel)
    book.close()
    return csv_out.getvalue().encode("utf-8-sig"), excel.getvalue()
