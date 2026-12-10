import csv
from decimal import Decimal
from functools import lru_cache
from pathlib import Path

import streamlit as st

from pricing_converter import (
    CALENDARS, EXTRA, FREQUENCIES, FUNDING_DEFAULTS, MAREX, business_date, coupon_per_period,
    day, decimal_value, frequency, plain, project,
)


@lru_cache(maxsize=1)
def underlying_labels():
    with Path(__file__).with_name("equity_underlyings.csv").open(encoding="utf-8", newline="") as source:
        return {row["Ticker"]: f"{row['Ticker']} | {row['Name']}" for row in csv.DictReader(source)}


def trade_form(seed, prefix, *, pasted=False):
    """Enter economic terms once. Both export layouts consume the returned record."""
    terms = dict.fromkeys(MAREX + EXTRA, "")

    def choice(host, field, label, options, default=None):
        initial = seed.get(field) or default
        index = options.index(initial) if initial in options else 0
        if pasted and field in ("Basket Type", "Barrier Type", "Autocall (Yes/No)") and not initial:
            index = None
        selected = host.selectbox(label, options, index=index, key=f"{prefix}-{field}")
        terms[field] = selected or ""
        return selected

    def number(host, field, label, default=None, step=1.0, minimum=None):
        initial = seed.get(field)
        if initial in ("", None, "Solve"):
            if pasted and field in MAREX:
                default = None
            initial = FUNDING_DEFAULTS.get(field, default)
        cast = int if isinstance(step, int) else float
        value = host.number_input(label, value=cast(str(initial).replace(",", "")) if initial is not None else None,
                                  min_value=minimum, step=step, key=f"{prefix}-{field}")
        terms[field] = "" if value is None else plain(Decimal(str(value)))
        return value

    def date_field(host, field, label, default=None):
        initial = day(seed[field], field) if seed.get(field) else default
        selected = host.date_input(label, initial, format="DD/MM/YYYY", key=f"{prefix}-{field}")
        terms[field] = selected.isoformat() if selected else ""
        return selected

    def flag(host, field, label, default=False):
        on = host.checkbox(label, value=seed.get(field, "Yes" if default else "No") == "Yes", key=f"{prefix}-{field}")
        terms[field] = "Yes" if on else "No"
        return on

    with st.container(border=True):
        a, b = st.columns([2, 1])
        structure = choice(a, "Structure", "Structure", ["Autocallable & BRC", "BRC", "Autocallable", "FCN/ELN", "ELN/FCN"])
        wrapper = choice(b, "Format", "Format", ["Swap", "Option"])
        a, b, c = st.columns(3)
        ccy = choice(a, "Currency", "Currency", list(CALENDARS))
        number(b, "Size", "Notional", step=100000.0, minimum=0.0)
        fixing = date_field(c, "Strike Date", "Initial fixing date")
        tickers = [seed[f"Bloomberg Ticker {n}"] for n in range(1, 6) if seed.get(f"Bloomberg Ticker {n}")]
        labels = underlying_labels()
        options = list(dict.fromkeys([*tickers, *labels, "SPX Index", "SX5E Index"]))
        assets = st.multiselect("Underlyings", options, format_func=lambda ticker: labels.get(ticker, ticker),
                                default=tickers, accept_new_options=True, max_selections=5,
                                placeholder="Search by Bloomberg ticker or underlying name", key=f"{prefix}-assets",
                                help="All underlyings use the close on the initial fixing date.")
        for i, ticker in enumerate(assets, 1):
            terms[f"Bloomberg Ticker {i}"] = ticker
        if len(assets) > 1:
            choice(st, "Basket Type", "Basket", ["Worst-of", "Best-of", "Equally Weighted"])
        else:
            terms["Basket Type"] = "Mono"
            if len(assets) == 1 and seed.get("Basket Type") not in ("", None, "Mono"):
                st.caption(f"The source basket is {seed['Basket Type']}. With one underlying the Hedge Fund export uses Mono.")

    with st.container(border=True):
        a, b = st.columns(2)
        tenor = number(a, "Tenor (m)", "Maturity (months)", 12, step=1, minimum=1)
        freq = choice(b, "Frequency", "Observation frequency", [*FREQUENCIES.values(), "In Fine"], "Quarterly")
        months = tenor if freq == "In Fine" else frequency(freq)
        a, b = st.columns(2)
        coupon = choice(a, "Coupon Type", "Coupon type", ["Conditional", "Fixed", "Guaranteed", "None"])
        modes = ["Reoffer", "Known terms"] if coupon == "None" else ["Reoffer", "Coupon", "Known terms"]
        default_mode = "Reoffer"
        if seed.get("Coupon p.a. (%)") == "Solve" and "Coupon" in modes:
            default_mode = "Coupon"
        elif seed.get("Reoffer / Upfront (%)"):
            default_mode = "Known terms"
        mode = b.segmented_control("Solve for", modes, default=default_mode, required=True, key=f"{prefix}-quote")
        if coupon != "None":
            a, b = st.columns(2)
            if mode == "Coupon":
                terms["Coupon p.a. (%)"] = "Solve"
            else:
                rate = number(a, "Coupon p.a. (%)", "Coupon per annum (%)", step=0.25)
                if rate is not None and months:
                    a.caption(f"{coupon_per_period(terms['Coupon p.a. (%)'], months)} per observation")
            if coupon == "Conditional":
                number(b, "Coupon Trigger Level (%)", "Coupon trigger (%)", step=1.0)
                flag(b, "Memory", "Memory coupon")
                terms["Coupon Step Down/Up (%)"] = b.text_input(
                    "Coupon barrier step or schedule (optional)", seed.get("Coupon Step Down/Up (%)", ""),
                    placeholder="-5 or 100/95/90", key=f"{prefix}-cpnstep")
            elif pasted and seed.get("Memory"):
                flag(b, "Memory", "Memory coupon")
        if mode == "Reoffer":
            choice(st, "Direction", "Direction", ["Marex receives", "Marex pays"])
        else:
            number(st, "Reoffer / Upfront (%)", "Signed reoffer / upfront (%)", step=0.05)
        default_call = "Yes" if structure.startswith("Autocallable") else "No"
        call = choice(st, "Autocall (Yes/No)", "Call provision", ["Yes", "Callable", "No"], None if pasted else default_call)
        if call in ("Yes", "Callable"):
            a, b = st.columns(2)
            number(a, "First Observation in (m)", "First autocall (months)", months, step=1, minimum=1)
        if call == "Yes" or (call == "Callable" and (seed.get("Autocall Trigger Level (%)") or seed.get("Autocall Step Down/Up (%)"))):
            number(b, "Autocall Trigger Level (%)", "Autocall trigger (%)", 100, step=1.0)
            a, b = st.columns(2)
            if a.checkbox("Step down / up", value=bool(seed.get("Autocall Step Down/Up (%)")), key=f"{prefix}-stepped"):
                terms["Autocall Step Down/Up (%)"] = a.text_input(
                    "Autocall step or level schedule", seed.get("Autocall Step Down/Up (%)", ""),
                    placeholder="-5 or 100/95/90", key=f"{prefix}-autocall-step")
        if call == "Yes":
            flag(b, "Autocall at maturity (Yes/No)", "Include autocall at maturity")
            if b.checkbox("Override autocall observation interval", value=bool(seed.get("Autocall observation interval (m)")),
                          key=f"{prefix}-custom-ko", help="By default autocalls follow the observation frequency."):
                number(b, "Autocall observation interval (m)", "Months between autocalls", months, step=1, minimum=1)

        if structure != "Autocallable":
            a, b = st.columns(2)
            strike = number(a, "Strike Level (%)", "Put strike (%)", 100, minimum=0.0)
            lev = seed.get("Downside Leverage (%)", "")
            if pasted:
                number(a, "Downside Leverage (%)", "Downside leverage (%)", step=1.0)
            else:
                leveraged = a.checkbox("Reciprocal-strike leverage", value=bool(lev and decimal_value(lev, "Leverage") != 100),
                                       key=f"{prefix}-leveraged")
                terms["Downside Leverage (%)"] = plain(round(Decimal(10000) / Decimal(str(strike)), 8)) if leveraged and strike else "100"
                if leveraged and strike:
                    a.caption(f"Downside leverage {terms['Downside Leverage (%)']}%")
            barrier = choice(b, "Barrier Type", "Barrier type", ["European", "Continuous", "American", "Daily", "Daily On Close", "None"])
            if barrier and barrier != "None":
                number(b, "Barrier Level", "Knock-in barrier (%)", step=1.0)
        else:
            terms["Barrier Type"] = "None"

    with st.expander("Funding and schedule conventions"):
        a, b = st.columns(2)
        offset = number(a, "Settlement Offset", "Settlement offset (business days)", step=1, minimum=0)
        if wrapper == "Swap":
            benchmarks = {"USD": "SOFR", "EUR": "ESTR", "GBP": "SONIA", "CHF": "SARON",
                          "JPY": "TONA", "CAD": "CORRA", "AUD": "AONIA"}
            terms["Rates Curve Index"] = a.text_input("Swap benchmark", seed.get("Rates Curve Index") or benchmarks.get(ccy, ""),
                                                     key=f"{prefix}-benchmark-{ccy}")
            if seed.get("Issuer / Spread", "")[:1].isalpha():
                terms["Issuer / Spread"] = b.text_input("Issuer name or swap spread (basis points)", seed["Issuer / Spread"],
                                                        key=f"{prefix}-issuer-spread")
            else:
                number(b, "Issuer / Spread", "Swap spread (basis points)", 0, step=0.5)
        # A supplied issue date remains explicit. Otherwise the fixing and settlement
        # offset provide a visible, overridable convention without a second date entry.
        if b.checkbox("Specify issue date", value=bool(seed.get("Issue Date")), key=f"{prefix}-custom-issue"):
            issue = date_field(b, "Issue Date", "Issue date")
        else:
            issue = business_date(fixing, CALENDARS[ccy](), offset) if fixing else None
            terms["Issue Date"] = issue.isoformat() if issue else ""
            if issue:
                b.caption(f"Issue date from fixing and settlement offset: {issue:%d %b %Y}")
        anchor = seed.get("Schedule start date")
        anchors = ["Initial fixing date", "Issue date", "Custom date"]
        initial = 0
        if anchor:
            anchor_date = day(anchor, "Schedule start date")
            initial = 1 if anchor_date == issue else 0 if anchor_date == fixing else 2
        roll = a.selectbox("Schedule rolls from", anchors, index=initial, key=f"{prefix}-roll")
        if roll == "Issue date":
            terms["Schedule start date"] = terms["Issue Date"]
        elif roll == "Custom date":
            date_field(a, "Schedule start date", "Schedule start date", fixing)
        if wrapper == "Swap":
            if st.checkbox("Use explicit swap payment dates", value=bool(seed.get("Swap Pay Dates")), key=f"{prefix}-explicit"):
                terms["Swap Pay Dates"] = st.text_area("Swap payment dates", seed.get("Swap Pay Dates", ""), key=f"{prefix}-paydates")
            else:
                if a.checkbox("Override swap payment frequency", value=bool(seed.get("Swap payment frequency (m)")),
                              key=f"{prefix}-custom-pay-frequency", help="By default, swap payments follow the observation frequency."):
                    number(a, "Swap payment frequency (m)", "Swap payment frequency (months)", months, step=1, minimum=1)
                else:
                    a.caption(f"Swap payments follow the observation frequency ({freq.lower()}).")
                number(b, "Payment lag (business days)", "Payment lag (business days)", step=1, minimum=0)
            number(a, "Swap Lookback", "Lookback (business days)", step=1, minimum=0)
            choice(b, "Swap Observation Shift", "Observation shift", ["With", "Without"])
            choice(a, "Swap Day Count Fraction", "Day count", ["ACT/360", "ACT/365"], "ACT/365" if ccy == "GBP" else "ACT/360")
        if pasted and seed.get("Capital Protected Level (%)"):
            number(a, "Capital Protected Level (%)", "Capital protected level (%)", step=1.0)
        terms["Trade name"] = st.text_input("Trade name (optional)", seed.get("Trade name", ""), key=f"{prefix}-name")
    return project(terms, MAREX + EXTRA)
