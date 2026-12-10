from __future__ import annotations

import csv
import html
import io
import json
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from email.message import EmailMessage
from email.policy import SMTP
from pathlib import Path
from typing import Any, Iterable

EMAIL_COLUMNS = [
    "Structure",
    "Format",
    "Rates Curve Index",
    "Issuer / Spread",
    "Currency",
    "Basket Type",
    "Size",
    "Bloomberg Ticker 1",
    "Bloomberg Ticker 2",
    "Bloomberg Ticker 3",
    "Bloomberg Ticker 4",
    "Bloomberg Ticker 5",
    "Reoffer / Upfront (%)",
    "Strike Date",
    "Tenor (m)",
    "Autocall (Yes/No)",
    "Frequency",
    "First Observation in (m)",
    "Autocall Trigger Level (%)",
    "Autocall Step Down/Up (%)",
    "Coupon Type",
    "Memory",
    "Coupon Trigger Level (%)",
    "Coupon Step Down/Up (%)",
    "Coupon p.a. (%)",
    "Strike Level (%)",
    "Downside Leverage (%)",
    "Barrier Type",
    "Barrier Level",
]

ALIASES = {
    "direction": ["direction", "side"],
    "size": ["size", "notional", "amount"],
    "assets": ["assets", "underlyings", "basket", "underlying assets"],
    "basket_type": ["basket type", "payoff basket type"],
    "maturity_date": ["maturity date", "maturity", "redemption date"],
    "currency": ["currency", "ccy"],
    "reference_date": ["reference date", "strike date", "initial valuation date"],
    "ko_barrier": ["ko barrier", "autocall barrier", "autocall trigger"],
    "coupon_barrier": ["coupon barrier", "coupon trigger"],
    "ki_barrier": ["ki barrier", "barrier level", "knock-in barrier"],
    "ki_monitoring": ["ki monitoring type", "barrier type", "knock-in monitoring"],
    "put_type": ["put type", "downside type"],
    "put_strike": ["put strike", "strike level"],
    "put_leverage": ["put leverage", "downside leverage"],
    "memory": ["memory", "memory coupon"],
    "coupons": ["coupons per observation", "coupon per observation", "coupon"],
    "coupon_dates": ["coupon dates", "payment dates"],
    "ko_dates": ["ko dates", "autocall dates", "observation dates"],
    "funding_type": ["funding type", "format"],
    "swap_benchmark": ["swap benchmark", "rates curve index", "benchmark"],
    "swap_spread": ["swap spread", "issuer spread", "spread"],
    "issue_date": ["issue date", "settlement date"],
    "reoffer": ["reoffer / upfront (%)", "reoffer", "upfront", "upfront (%)", "bid"],
    "coupon_pa": ["coupon p.a. (%)", "coupon pa", "annual coupon", "coupon p.a."],
    "strike_forward": ["strike forward (bd)", "strike forward", "bd"],
}

# Basket Type values used by the pricer and their Agile email labels.
BASKET_TYPES = {
    "basket": "Equally Weighted Basket",
    "equallyweighted": "Equally Weighted Basket",
    "equallyweightedbasket": "Equally Weighted Basket",
    "ew": "Equally Weighted Basket",
    "ewbasket": "Equally Weighted Basket",
    "worstof": "Worst Of",
    "worstofbasket": "Worst Of",
    "wo": "Worst Of",
    "bestof": "Best Of",
    "bo": "Best Of",
}

COUNTERPARTY_SUBJECT = {
    "MORGAN STANLEY": "MS",
    "MS": "MS",
    "BNPP": "BNP",
    "BNP": "BNP",
    "SOCIETE GENERALE": "SG",
    "SG": "SG",
    "CITI": "CITI",
    "CITIBANK": "CITI",
    "JPM": "JPM",
    "JPMORGAN": "JPM",
    "BARCLAYS": "BARCLAYS",
    "HSBC": "HSBC",
    "UBS": "UBS",
}

# KO barrier levels above this (in %) are placeholders for "no autocall on this
# date" (e.g. 9999999% on the first observation). Such periods are treated as
# non-callable (None in the pricer) and skipped when deriving the autocall terms.
NO_AUTOCALL_THRESHOLD = 200.0

# KI monitoring values meaning the product has no knock-in barrier.
NO_BARRIER_VALUES = {"", "NONE", "NA", "N/A", "NO", "NULL", "-"}


@dataclass
class MappingResult:
    fields: dict[str, str]
    source: dict[str, str]
    unmapped_source_fields: dict[str, str] = field(default_factory=dict)
    review_notes: list[str] = field(default_factory=list)
    trade_id: str = ""
    subject: str = "@AGILE"


def _normalise_label(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = re.sub(r"[_\-/]+", " ", text)
    text = re.sub(r"[^a-z0-9%(). ]+", "", text)
    return re.sub(r"\s+", " ", text).strip()


def _clean_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d-%b-%y")
    return str(value).strip()


def _decode_csv_text(raw: bytes) -> str:
    """Decode CSV exports without introducing Unicode replacement characters.

    Excel/Windows CSV exports are frequently UTF-8, UTF-16, or Windows-1252.
    Decoding UTF-8 with ``errors="replace"`` turns otherwise valid punctuation
    and accented characters into U+FFFD, which Outlook often renders as ``?``.
    """
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    # latin-1 is exhaustive, so this is only a defensive fallback.
    return raw.decode("utf-8-sig")


def _parse_csv_text(text: str, delimiter: str | None = None) -> list[list[str]]:
    """Parse CSV text whatever its line endings.

    Marex/Vizibility and Excel-for-Mac exports use bare CR (``\\r``) line
    endings. ``io.StringIO(text)`` only splits on ``\\n``, so the csv module
    sees one giant line and raises "new-line character seen in unquoted
    field". Opening the buffer with ``newline=""`` lets the csv module handle
    CR, LF and CRLF itself, while still keeping line breaks that sit inside
    quoted cells.
    """
    text = text.lstrip("\ufeff").replace("\x00", "")
    if delimiter is None:
        sample = text[:4096]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            delimiter = dialect.delimiter
        except csv.Error:
            delimiter = ","
    return list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))


def _read_rows(path_or_bytes: str | Path | bytes, filename: str | None = None) -> list[list[Any]]:
    if isinstance(path_or_bytes, bytes):
        raw = path_or_bytes
        suffix = Path(filename or "input.csv").suffix.lower()
    else:
        path = Path(path_or_bytes)
        raw = path.read_bytes()
        suffix = path.suffix.lower()

    if suffix in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        wb = load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
        try:
            ws = wb[wb.sheetnames[0]]
            rows = [
                [_excel_cell_value(cell) for cell in row]
                for row in ws.iter_rows()
            ]
        finally:
            wb.close()
    else:
        rows = _parse_csv_text(_decode_csv_text(raw), "\t" if suffix == ".tsv" else None)

    rows = [row for row in rows if any(_clean_value(value) for value in row)]
    if not rows:
        raise ValueError("The file contains no usable rows.")
    return rows


def _excel_cell_value(cell: Any) -> Any:
    """Keep dates and convert Excel percentage cells to percentage points.

    Excel stores 60% as 0.6. The mapper expects 60, as in CSV exports.
    Use the cell format rather than guessing from the size of the number:
    an unformatted 0.6 can legitimately mean 0.6%.
    """
    value = cell.value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Quoted and escaped percent signs are display literals, not scaling.
        number_format = re.sub(r'"[^\"]*"|\\.', "", cell.number_format or "")
        if "%" in number_format:
            return f"{value * 100:.15g}%"
    return value


def load_trade_file(
    path_or_bytes: str | Path | bytes,
    filename: str | None = None,
) -> list[tuple[dict[str, str], str]]:
    """Load one or many trades from CSV/XLSX.

    Supported layouts:
    1. Single key/value trade: field names in column A, values in column B.
    2. Multi-trade matrix: field names in column A, one trade per following column.
    3. Standard table: headers in the first row, one trade per following row.
    """
    rows = _read_rows(path_or_bytes, filename)
    max_columns = max(len(row) for row in rows)
    first_row = rows[0]
    first_cell = _clean_value(first_row[0] if first_row else "")
    first_row_trade_ids = [
        _clean_value(first_row[index] if index < len(first_row) else "")
        for index in range(1, max_columns)
    ]
    labelled_rows = sum(1 for row in rows[1:] if row and _clean_value(row[0]))

    id_headers = {"trade id", "trade name", "id", "name", "reference id"}
    source_labels = {_normalise_label(a) for aliases in ALIASES.values() for a in aliases}
    headings = [_normalise_label(cell) for cell in first_row]
    # A key/value line such as "Basket Type,Basket" also contains two known labels.
    first_column_labels = {_normalise_label(row[0]) for row in rows[1:] if row}
    if headings[0] in ALIASES["basket_type"]:
        # In a row-oriented table, "Basket" can also be the first trade's value.
        first_column_labels.discard("basket")
    field_rows_follow = bool(first_column_labels & source_labels)
    is_table = sum(h in source_labels or h in id_headers for h in headings) >= 2 and not field_rows_follow

    # Matrix layout: blank or trade-name corner, one trade per following column.
    is_matrix = (
        max_columns > 2
        and (not first_cell or _normalise_label(first_cell) in id_headers)
        and not is_table
        and sum(bool(value) for value in first_row_trade_ids) >= 2
        and labelled_rows >= max(2, (len(rows) - 1) // 2)
    )
    if is_matrix:
        trades: list[tuple[dict[str, str], str]] = []
        for column_index in range(1, max_columns):
            trade_id = _clean_value(first_row[column_index] if column_index < len(first_row) else "")
            source: dict[str, str] = {}
            for row in rows[1:]:
                key = _clean_value(row[0] if row else "")
                value = _clean_value(row[column_index] if column_index < len(row) else "")
                if key:
                    source[key] = value
            if source and (trade_id or any(source.values())):
                trades.append((source, trade_id or f"Trade {column_index}"))
        if not trades:
            raise ValueError("No trades were found in the multi-column file.")
        return trades

    # Single key/value layout.
    key_value_rows = sum(
        1 for row in rows if len(row) >= 2 and _clean_value(row[0])
    )
    is_key_value = key_value_rows >= max(2, len(rows) // 2)
    if not is_table and (is_key_value or (len(rows) == 1 and len(first_row) == 2)):
        source: dict[str, str] = {}
        trade_id = ""
        for row_index, row in enumerate(rows):
            key = _clean_value(row[0] if row else "")
            value = _clean_value(row[1] if len(row) > 1 else "")
            if row_index == 0 and not key and value:
                trade_id = value
                continue
            if key:
                source[key] = value
        return [(source, trade_id)]

    # Standard tabular layout: first row contains headers and each later row is a trade.
    headers = [_clean_value(value) for value in rows[0]]
    trades = []
    for row_number, row in enumerate(rows[1:], start=1):
        source = {
            header: _clean_value(row[index] if index < len(row) else "")
            for index, header in enumerate(headers)
            if header
        }
        if not any(source.values()):
            continue
        trade_id = ""
        for header, value in source.items():
            if _normalise_label(header) in id_headers and value:
                trade_id = value
                break
        trades.append((source, trade_id or f"Trade {row_number}"))
    if not trades:
        raise ValueError("The file does not contain any trade rows.")
    return trades


def load_key_value_file(
    path_or_bytes: str | Path | bytes,
    filename: str | None = None,
) -> tuple[dict[str, str], str]:
    """Backward-compatible helper that returns the first trade only."""
    return load_trade_file(path_or_bytes, filename)[0]


def _canonical_values(source: dict[str, str]) -> tuple[dict[str, str], dict[str, str]]:
    normalized_source = {_normalise_label(key): value for key, value in source.items()}
    used: set[str] = set()
    canonical: dict[str, str] = {}
    for canonical_name, aliases in ALIASES.items():
        for alias in aliases:
            normalized_alias = _normalise_label(alias)
            if normalized_alias in normalized_source:
                canonical[canonical_name] = normalized_source[normalized_alias]
                used.add(normalized_alias)
                break
    unmapped = {
        key: value
        for key, value in source.items()
        if _normalise_label(key) not in used
    }
    return canonical, unmapped


def _split_values(value: str) -> list[str]:
    text = str(value or "").strip()
    if not text or text.upper() in {"NA", "N/A", "NONE", "NULL"}:
        return []
    text = text.strip("[]")
    return [part.strip().strip("'\"") for part in text.split(",") if part.strip().strip("'\"")]


def _parse_date(value: str) -> datetime | None:
    value = str(value or "").strip()
    for date_format in ("%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(value, date_format)
        except ValueError:
            continue
    return None


def _first_date(value: str) -> datetime | None:
    values = _split_values(value)
    return _parse_date(values[0]) if values else _parse_date(value)


def _months_between(start: datetime | None, end: datetime | None) -> str:
    if not start or not end:
        return ""
    months = (end.year - start.year) * 12 + end.month - start.month
    if end.day < start.day:
        months -= 1
    return str(max(months, 0))


def _percentage_number(value: str) -> str:
    values = _split_values(value)
    text = values[0] if values else str(value or "")
    text = text.strip().replace("%", "").replace(",", "")
    if not text or text.upper() in {"NA", "N/A", "NONE"}:
        return ""
    try:
        number = float(text)
        return f"{number:g}"
    except ValueError:
        return text


def _to_float(value: str) -> float | None:
    try:
        return float(str(value).replace("%", "").replace(",", "").strip())
    except ValueError:
        return None


def _autocall_schedule(
    ko_barrier: str,
    ko_dates: str,
) -> tuple[list[str], list[str], list[str], list[str]]:
    """Split the KO schedule into callable and non-callable periods.

    Any period whose KO barrier is above ``NO_AUTOCALL_THRESHOLD`` is treated
    as "no autocall" (None in the pricer). Returns
    ``(callable_barriers, callable_dates, skipped_dates, notes)``.
    """
    barriers = _split_values(ko_barrier)
    dates = _split_values(ko_dates)
    notes: list[str] = []

    if not dates:
        return barriers, [], [], notes
    if not barriers:
        return [], dates, [], notes

    # A single KO level applies to every observation date.
    if len(barriers) == 1 and len(dates) > 1:
        barriers = barriers * len(dates)
    elif len(barriers) != len(dates):
        notes.append(
            f"KO Barrier has {len(barriers)} levels but KO Dates has {len(dates)} dates; "
            "they were paired in order. Review the autocall schedule."
        )

    callable_barriers: list[str] = []
    callable_dates: list[str] = []
    skipped_dates: list[str] = []
    for barrier, date in zip(barriers, dates):
        level = _to_float(barrier)
        if level is not None and level > NO_AUTOCALL_THRESHOLD:
            skipped_dates.append(date)
            continue
        callable_barriers.append(barrier)
        callable_dates.append(date)
    return callable_barriers, callable_dates, skipped_dates, notes


def _schedule_level(value: str) -> str:
    """Format a barrier level for a schedule: 100 -> "100", 95.1 -> "95.10"."""
    number = _to_float(value)
    if number is None:
        return str(value).strip()
    if number.is_integer():
        return str(int(number))
    return f"{number:.2f}"


def _barrier_schedule(value: str, no_autocall_above: float | None = None) -> str:
    """Full barrier schedule, e.g. "None/100/100/95.10/95.10/90.20".

    Levels above ``no_autocall_above`` are shown as "None" (no autocall on
    that observation, matching the pricer).
    """
    parts = []
    for part in _split_values(value):
        number = _to_float(part)
        if no_autocall_above is not None and number is not None and number > no_autocall_above:
            parts.append("None")
        else:
            parts.append(_schedule_level(part))
    return "/".join(parts)


def _step_or_schedule(levels: list[str] | str, full_value: str, no_autocall_above: float | None = None) -> str:
    """Constant step (e.g. "-2") if there is one, otherwise the full schedule."""
    step = _step(levels)
    if step == "Variable":
        return _barrier_schedule(full_value, no_autocall_above)
    return step


def _is_zero_or_blank(value: str) -> bool:
    number = _to_float(value) if value else None
    return not value or (number is not None and number == 0)


def _coupon_per_annum(canonical: dict[str, str]) -> tuple[str, str]:
    """Return (Coupon p.a. (%), review note).

    Uses an explicit coupon p.a. if the file has one. Otherwise annualises the
    coupon per observation using the coupon (or KO) date frequency, e.g.
    1.97% quarterly -> 7.88% p.a. A zero or missing coupon counts as "no coupon".
    """
    explicit = _percentage_number(canonical.get("coupon_pa", ""))
    if not _is_zero_or_blank(explicit):
        return explicit, ""

    per_observation = _percentage_number(canonical.get("coupons", ""))
    if _is_zero_or_blank(per_observation):
        return "", ""
    rate = _to_float(per_observation)
    if rate is None:
        return "", f"Coupon per observation '{per_observation}' could not be read. Enter Coupon p.a. manually."

    _, gap = _frequency(canonical.get("coupon_dates", "") or canonical.get("ko_dates", ""))
    if not gap or int(gap) == 0:
        return "", (
            f"Coupon per observation is {per_observation}%, but the coupon frequency could not be "
            "determined to annualise it. Enter Coupon p.a. manually."
        )
    per_annum = round(rate * 12 / int(gap), 6)
    return f"{per_annum:g}", (
        f"Coupon p.a. annualised from {per_observation}% per observation "
        f"x {12 // int(gap) if 12 % int(gap) == 0 else round(12 / int(gap), 4)} per year."
    )


def _yes_no(value: str) -> str:
    text = str(value or "").strip().upper()
    if text in {"TRUE", "YES", "Y", "1"}:
        return "Yes"
    if text in {"FALSE", "NO", "N", "0"}:
        return "No"
    return str(value or "").strip()


def _tickers(assets: str) -> list[str]:
    result = []
    for asset in _split_values(assets):
        ticker = re.sub(r"\s+(Index|Equity|Curncy|Comdty|Corp|Govt)$", "", asset, flags=re.I).strip()
        result.append(ticker)
    return result[:5]


def _frequency(dates_value: str | list[str]) -> tuple[str, str]:
    raw_dates = dates_value if isinstance(dates_value, list) else _split_values(dates_value)
    dates = [_parse_date(value) for value in raw_dates]
    dates = [date for date in dates if date]
    if len(dates) < 2:
        return "", ""
    gaps = []
    for left, right in zip(dates, dates[1:]):
        months = (right.year - left.year) * 12 + right.month - left.month
        if right.day < left.day - 5:
            months -= 1
        gaps.append(max(months, 0))
    gap = Counter(gaps).most_common(1)[0][0]
    labels = {1: "Monthly", 3: "Quarterly", 6: "Semi Annually", 12: "Annually"}
    return labels.get(gap, f"Every {gap} months"), str(gap)


def _step(value: str | list[str]) -> str:
    parts = value if isinstance(value, list) else _split_values(value)
    numbers = []
    for part in parts:
        try:
            numbers.append(float(part.replace("%", "")))
        except ValueError:
            return "Variable"
    if len(numbers) < 2 or len(set(numbers)) == 1:
        return ""
    differences = [round(right - left, 8) for left, right in zip(numbers, numbers[1:])]
    if len(set(differences)) == 1:
        return f"{differences[0]:g}"
    return "Variable"


def _subject_from_direction(direction: str) -> str:
    upper = str(direction or "").upper()
    for key, code in COUNTERPARTY_SUBJECT.items():
        if key in upper:
            return f"@AGILE {code}"
    token = re.split(r"\s+", upper.strip())[0] if upper.strip() else ""
    return f"@AGILE {token}".strip()


def map_trade(
    source: dict[str, str],
    trade_id: str = "",
    manual_overrides: dict[str, str] | None = None,
) -> MappingResult:
    canonical, unmapped = _canonical_values(source)
    notes: list[str] = []

    tickers = _tickers(canonical.get("assets", ""))
    strike_date = _first_date(canonical.get("reference_date", ""))
    maturity = _parse_date(canonical.get("maturity_date", ""))

    # Autocall schedule: periods with a KO barrier above 200% are non-callable,
    # so the first observation moves to the first callable date.
    callable_barriers, callable_dates, skipped_dates, schedule_notes = _autocall_schedule(
        canonical.get("ko_barrier", ""),
        canonical.get("ko_dates", ""),
    )
    notes.extend(schedule_notes)
    if skipped_dates:
        notes.append(
            f"KO barrier above {NO_AUTOCALL_THRESHOLD:g}% on {', '.join(skipped_dates)}: "
            "set as no autocall (None in the pricer); first observation adjusted."
        )
    first_ko = _parse_date(callable_dates[0]) if callable_dates else None
    frequency, _ = _frequency(callable_dates)
    has_ko = bool(callable_dates)
    if skipped_dates and not has_ko:
        notes.append("Every KO barrier is above the no-autocall threshold, so the trade is not autocallable.")

    has_put = bool(
        canonical.get("put_type", "")
        and canonical.get("put_type", "").upper() not in {"NA", "N/A", "NONE"}
    )
    if has_ko and has_put:
        structure = "Autocallable & BRC"
    elif has_ko:
        structure = "Autocallable"
    elif has_put:
        structure = "BRC"
    else:
        structure = ""
        notes.append("Structure could not be classified automatically.")

    # Knock-in barrier: if there is no barrier (level missing, or monitoring type
    # NONE / N/A), Barrier Type is "None" and Barrier Level is left blank.
    knock_in = canonical.get("ki_barrier", "")
    ki_monitoring = canonical.get("ki_monitoring", "").strip()
    knock_in_missing = not _split_values(knock_in)
    no_monitoring = "ki_monitoring" in canonical and ki_monitoring.upper() in NO_BARRIER_VALUES
    no_barrier = knock_in_missing or no_monitoring
    barrier_type = "None" if no_barrier else (ki_monitoring or "Review")
    barrier_level = "" if no_barrier else _percentage_number(knock_in)

    # Autocall trigger / step down:
    # - clear step pattern -> starting trigger in "Autocall Trigger Level (%)"
    #   and the constant step in "Autocall Step Down/Up (%)";
    # - variable step down -> trigger left blank and the full schedule
    #   (e.g. None/100/100/95.10/...) goes in "Autocall Step Down/Up (%)".
    autocall_trigger = ""
    autocall_step = ""
    if has_ko and callable_barriers:
        if _step(callable_barriers) == "Variable":
            autocall_step = _barrier_schedule(canonical.get("ko_barrier", ""), NO_AUTOCALL_THRESHOLD)
        else:
            autocall_trigger = _percentage_number(callable_barriers[0])
            autocall_step = _step(callable_barriers)

    coupon_barrier = canonical.get("coupon_barrier", "")
    coupon_barrier_value = _percentage_number(coupon_barrier)
    if coupon_barrier_value == "0":
        coupon_type = "Guaranteed"
    elif _split_values(coupon_barrier):
        coupon_type = "Conditional"
    else:
        coupon_type = "Fixed"

    # Coupon vs upfront: if a coupon is available, fill Coupon p.a. and leave
    # Reoffer / Upfront blank; if only an upfront is available, fill it and
    # leave Coupon p.a. blank.
    coupon_pa, coupon_note = _coupon_per_annum(canonical)
    if coupon_note:
        notes.append(coupon_note)
    upfront = "" if coupon_pa else _percentage_number(canonical.get("reoffer", ""))

    basket = canonical.get("basket_type", "").strip()
    basket_key = re.sub(r"[\s_\-/]+", "", basket.casefold())
    if basket_key in BASKET_TYPES:
        basket = BASKET_TYPES[basket_key]
    elif basket_key in {"", "na", "none", "single"}:
        basket = ""
        if len(tickers) > 1:
            notes.append("Basket Type is missing for this multi-asset trade. Confirm the basket type.")
    elif basket_key != "mono":
        notes.append(f"Unrecognised Basket Type '{basket}'. Confirm the source value before sending.")

    fields = {column: "" for column in EMAIL_COLUMNS}
    fields.update(
        {
            "Structure": structure,
            "Format": canonical.get("funding_type", ""),
            "Rates Curve Index": canonical.get("swap_benchmark", ""),
            "Issuer / Spread": _percentage_number(canonical.get("swap_spread", "")),
            "Currency": canonical.get("currency", ""),
            "Basket Type": basket,
            "Size": re.sub(r"[^0-9.-]", "", canonical.get("size", "")),
            "Reoffer / Upfront (%)": upfront,
            "Strike Date": strike_date.strftime("%d/%m/%Y") if strike_date else "",
            "Tenor (m)": _months_between(strike_date, maturity),
            "Autocall (Yes/No)": "Yes" if has_ko else "No",
            "Frequency": frequency,
            "First Observation in (m)": _months_between(strike_date, first_ko),
            "Autocall Trigger Level (%)": autocall_trigger,
            "Autocall Step Down/Up (%)": autocall_step,
            "Coupon Type": coupon_type,
            "Memory": _yes_no(canonical.get("memory", "")),
            "Coupon Trigger Level (%)": _percentage_number(coupon_barrier),
            "Coupon Step Down/Up (%)": _step_or_schedule(coupon_barrier, coupon_barrier),
            "Coupon p.a. (%)": coupon_pa,
            "Strike Level (%)": _percentage_number(canonical.get("put_strike", "")),
            "Downside Leverage (%)": _percentage_number(canonical.get("put_leverage", "")),
            "Barrier Type": barrier_type,
            "Barrier Level": barrier_level,
        }
    )
    for index, ticker in enumerate(tickers, start=1):
        fields[f"Bloomberg Ticker {index}"] = ticker

    if not coupon_pa and not upfront:
        notes.append("Neither a coupon nor a Reoffer / Upfront (%) was found. Add one manually.")
    if has_put and not canonical.get("strike_forward"):
        notes.append("Strike Forward (Bd) is missing. Add it if Agile requires this field.")

    if manual_overrides:
        for key, value in manual_overrides.items():
            if key in fields:
                fields[key] = str(value)

    return MappingResult(
        fields=fields,
        source=source,
        unmapped_source_fields=unmapped,
        review_notes=notes,
        trade_id=trade_id,
        subject=_subject_from_direction(canonical.get("direction", "")),
    )


def map_trades(trades: Iterable[tuple[dict[str, str], str]]) -> list[MappingResult]:
    return [map_trade(source, trade_id) for source, trade_id in trades]


def _field_rows(fields_or_rows: dict[str, str] | Iterable[dict[str, str]]) -> list[dict[str, str]]:
    if isinstance(fields_or_rows, dict):
        return [fields_or_rows]
    return list(fields_or_rows)


def _html_cell_text(value: Any) -> str:
    text = "" if value is None else str(value)
    # Remove control characters that can corrupt HTML/MIME while preserving tabs/newlines.
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", text)
    escaped = html.escape(text, quote=True)
    return escaped.replace("\r\n", "<br>").replace("\r", "<br>").replace("\n", "<br>")


def build_html_table(fields_or_rows: dict[str, str] | Iterable[dict[str, str]]) -> str:
    """Build Outlook-safe HTML using inline styles only.

    Desktop Outlook uses the Microsoft Word rendering engine and ignores or
    inconsistently applies several modern CSS features. Keeping all critical
    table styling inline produces a much more stable result in Outlook and in
    downloaded .eml files.
    """
    rows = _field_rows(fields_or_rows)
    table_style = (
        "border-collapse:collapse;border-spacing:0;"
        "mso-table-lspace:0pt;mso-table-rspace:0pt;"
        "font-family:Arial,Helvetica,sans-serif;font-size:10px;color:#111111;"
    )
    header_style = (
        "border:1px solid #b7b7b7;background-color:#f2f2f2;"
        "padding:4px 6px;font-family:Arial,Helvetica,sans-serif;font-size:10px;"
        "font-weight:700;text-align:left;vertical-align:top;white-space:normal;"
    )
    cell_style = (
        "border:1px solid #b7b7b7;padding:4px 6px;"
        "font-family:Arial,Helvetica,sans-serif;font-size:10px;"
        "text-align:left;vertical-align:top;white-space:normal;"
    )

    headers = "".join(
        f'<th style="{header_style}">{_html_cell_text(column)}</th>'
        for column in EMAIL_COLUMNS
    )
    body_rows = []
    for fields in rows:
        values = "".join(
            f'<td style="{cell_style}">{_html_cell_text(fields.get(column, ""))}</td>'
            for column in EMAIL_COLUMNS
        )
        body_rows.append(f"<tr>{values}</tr>")
    body = "".join(body_rows)

    return f"""<!doctype html>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>
<body style="margin:0;padding:0;font-family:Arial,Helvetica,sans-serif;font-size:10px;color:#111111;">
<table role="table" cellpadding="0" cellspacing="0" border="0" style="{table_style}">
<thead><tr>{headers}</tr></thead>
<tbody>{body}</tbody>
</table>
</body>
</html>"""


_COPY_PREVIEW_SCRIPT = """
<script>
(function () {
  const button = document.getElementById("copy-table-btn");
  const status = document.getElementById("copy-table-status");
  const container = document.getElementById("email-table");

  function plainText() {
    return Array.from(container.querySelectorAll("tr"))
      .map(function (row) {
        return Array.from(row.children).map(function (cell) { return cell.innerText; }).join("\\t");
      })
      .join("\\n");
  }

  function copyBySelection() {
    const selection = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(container);
    selection.removeAllRanges();
    selection.addRange(range);
    let ok = false;
    try { ok = document.execCommand("copy"); } catch (err) { ok = false; }
    selection.removeAllRanges();
    return ok;
  }

  async function copyTable() {
    // Copy as rich HTML (keeps borders/formatting when pasted into Outlook)
    // with a tab-separated plain-text fallback for Excel / plain editors.
    if (navigator.clipboard && window.ClipboardItem) {
      try {
        await navigator.clipboard.write([
          new ClipboardItem({
            "text/html": new Blob([container.innerHTML], { type: "text/html" }),
            "text/plain": new Blob([plainText()], { type: "text/plain" }),
          }),
        ]);
        return true;
      } catch (err) {
        // Clipboard API blocked (e.g. iframe permissions): fall back below.
      }
    }
    return copyBySelection();
  }

  button.addEventListener("click", async function () {
    const ok = await copyTable();
    status.textContent = ok
      ? "Copied - paste into Outlook"
      : "Copy blocked by the browser - select the table and press Ctrl+C";
    status.style.color = ok ? "#1a7f37" : "#b42318";
    setTimeout(function () { status.textContent = ""; }, 4000);
  });
})();
</script>
"""


def build_preview_with_copy_button(fields_or_rows: dict[str, str] | Iterable[dict[str, str]]) -> str:
    """Email preview table with a "Copy table" button above it.

    The button copies the table exactly as it will appear in the email, so it
    can be pasted straight into an Outlook message.
    """
    document = build_html_table(fields_or_rows)
    match = re.search(r"<table.*</table>", document, flags=re.S)
    table = match.group(0) if match else document
    button_style = (
        "font-family:Arial,Helvetica,sans-serif;font-size:12px;padding:6px 12px;"
        "border:1px solid #b7b7b7;border-radius:4px;background:#ffffff;cursor:pointer;"
    )
    return (
        '<div style="font-family:Arial,Helvetica,sans-serif;">'
        '<div style="margin:0 0 8px 0;">'
        f'<button id="copy-table-btn" type="button" style="{button_style}">Copy table</button>'
        '<span id="copy-table-status" style="margin-left:10px;font-size:12px;"></span>'
        "</div>"
        f'<div id="email-table">{table}</div>'
        "</div>"
        + _COPY_PREVIEW_SCRIPT
    )


def build_eml(
    to_address: str,
    subject: str,
    fields_or_rows: dict[str, str] | Iterable[dict[str, str]],
) -> bytes:
    """Create an Outlook-friendly RFC 5322 message with explicit UTF-8 encoding."""
    message = EmailMessage(policy=SMTP)
    message["To"] = to_address
    message["Subject"] = subject
    message.set_content(
        "This message contains an HTML trade table. Please open it in an HTML-capable email client.",
        charset="utf-8",
        cte="base64",
    )
    message.add_alternative(
        build_html_table(fields_or_rows),
        subtype="html",
        charset="utf-8",
        cte="base64",
    )
    return message.as_bytes(policy=SMTP)


def combined_subject(results: Iterable[MappingResult]) -> str:
    subjects = {result.subject for result in results if result.subject}
    if len(subjects) == 1:
        return next(iter(subjects))
    if not subjects:
        return "@AGILE"
    return "@AGILE MULTI"


def save_outputs(
    results: MappingResult | Iterable[MappingResult],
    output_dir: str | Path,
    to_address: str = "Agile@marexfp.com",
) -> dict[str, Path]:
    result_list = [results] if isinstance(results, MappingResult) else list(results)
    if not result_list:
        raise ValueError("There are no mapped trades to save.")

    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)
    html_path = output / "generated_trade_email.html"
    eml_path = output / "generated_trade_email.eml"
    json_path = output / "mapping_result.json"

    subject = combined_subject(result_list)
    field_rows = [result.fields for result in result_list]
    html_path.write_text(build_html_table(field_rows), encoding="utf-8")
    eml_path.write_bytes(build_eml(to_address, subject, field_rows))
    json_path.write_text(
        json.dumps(
            {
                "subject": subject,
                "trades": [
                    {
                        "trade_id": result.trade_id,
                        "fields": result.fields,
                        "review_notes": result.review_notes,
                        "unmapped_source_fields": result.unmapped_source_fields,
                    }
                    for result in result_list
                ],
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    return {"html": html_path, "eml": eml_path, "json": json_path}


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Convert one or many trade rows into an Agile-style email.")
    parser.add_argument("input_file")
    parser.add_argument("--output-dir", default="output")
    parser.add_argument("--to", default="Agile@marexfp.com")
    args = parser.parse_args()

    loaded_trades = load_trade_file(args.input_file)
    mapped_results = map_trades(loaded_trades)
    outputs = save_outputs(mapped_results, args.output_dir, args.to)
    print(json.dumps({key: str(value) for key, value in outputs.items()}, indent=2))
    for result in mapped_results:
        if result.review_notes:
            print(f"\nReview notes for {result.trade_id or 'trade'}:")
            for note in result.review_notes:
                print(f"- {note}")
