from __future__ import annotations

import hashlib
import os
from pathlib import Path

import pandas as pd
import streamlit as st

from pricer_form import trade_form
from pricing_converter import (
    CouponFrequencyRequired, EXTRA, FREQUENCIES, FUNDING_DEFAULTS, JS, MAREX, file_bytes, output_grid, pricer_to_js, pricer_to_marex,
    is_barrier_schedule, normalise_barrier_step, parse_marex_paste, project, read_input, require, to_jane_street, validate_js, validate_marex,
)


def example_trade():
    return {
        "Structure": "Autocallable & BRC", "Format": "Swap", "Rates Curve Index": "SOFR",
        "Issuer / Spread": "15", "Currency": "USD", "Size": "1000000",
        "Bloomberg Ticker 1": "SPX Index", "Bloomberg Ticker 2": "SX5E Index",
        "Reoffer / Upfront (%)": "-0.5", "Tenor (m)": "12", "Autocall (Yes/No)": "Yes",
        "Frequency": "Quarterly", "First Observation in (m)": "6",
        "Autocall Trigger Level (%)": "100", "Autocall Step Down/Up (%)": "-2",
        "Coupon Type": "Conditional", "Memory": "Yes", "Coupon Trigger Level (%)": "70",
        "Coupon p.a. (%)": "8", "Strike Level (%)": "100", "Downside Leverage (%)": "100",
        "Barrier Type": "European", "Barrier Level": "60", "Strike Date": "2027-01-06",
        "Issue Date": "2027-01-13", "Basket Type": "Worst-of", "Trade name": "Illustrative USD autocall",
        **FUNDING_DEFAULTS,
        "Swap Observation Shift": "With", "Swap Day Count Fraction": "ACT/360",
    }


def edit_terms(rows, groups, identity):
    edited = [{} for _ in rows]
    tabs = st.tabs([title for title, _ in groups])
    for tab, (title, fields) in zip(tabs, groups):
        data = {"Field": fields}
        for i, trade in enumerate(rows, 1):
            data[f"Trade {i}"] = [trade.get(f, "") for f in fields]
        frame = tab.data_editor(
            pd.DataFrame(data), disabled=["Field"], hide_index=True, width="stretch",
            height=min(385, 38 + 35 * len(fields)),
            column_config={"Field": st.column_config.TextColumn(width="medium", pinned=True)},
            key=f"terms-{identity}-{title}",
        )
        for i, trade in enumerate(edited, 1):
            trade.update(zip(fields, frame[f"Trade {i}"].fillna("").astype(str).str.strip()))
    return edited


PRICER_GROUPS = [
    ("Request", JS[:15]), ("Payoff and observations", JS[15:26]), ("Settlement and funding", JS[26:])
]


# A5:AB6 from the Autocall Converter worksheet. Empty cells are significant.
WORKBOOK_PASTE_EXAMPLE = "\t".join(MAREX) + "\n" + "\t".join([
    "Autocallable & BRC", "Swap", "SOFR", "12", "USD", "1000000",
    "SSMI", "STOXX50E", "SPX", "", "", "", "-1.2", "18", "Yes", "QUARTERLY",
    "3", "", "", "Conditional", "Yes", "80", "", "12", "80", "125", "European", "100",
])


def grid_text(frame):
    populated = frame.loc[frame.ne("").any(axis=1)]
    include_headers = len(populated) == 1 and list(frame.columns) != MAREX
    return populated.to_csv(index=False, header=include_headers, sep="\t", lineterminator="\n").rstrip("\n")


def apply_marex_table(text, *, update_grid=False):
    try:
        seed = parse_marex_paste(text)
    except ValueError as error:
        st.session_state.marex_paste_error = f"Table was not applied. {error}"
        return
    if update_grid:
        columns = MAREX + [k for k in EXTRA if seed[k]]
        base_row = [seed[c] for c in columns]
        st.session_state.marex_grid_revision = st.session_state.get("marex_grid_revision", 0) + 1
        st.session_state.marex_grid_row = base_row
        st.session_state.marex_grid_columns = columns
        text = grid_text(pd.DataFrame([base_row], columns=columns))
    st.session_state.marex_paste_seed = seed
    st.session_state.marex_applied_row = text
    st.session_state.marex_paste_revision = st.session_state.get("marex_paste_revision", 0) + 1
    st.session_state.pop("marex_paste_error", None)


def apply_copied_text():
    apply_marex_table(st.session_state.marex_copy_text, update_grid=True)


def reset_marex_table(example=False):
    # A fresh editor key discards the previous cell deltas as well as its base row.
    st.session_state.marex_grid_revision = st.session_state.get("marex_grid_revision", 0) + 1
    st.session_state.marex_grid_row = WORKBOOK_PASTE_EXAMPLE.splitlines()[1].split("\t") if example else [""] * len(MAREX)
    st.session_state.marex_grid_columns = MAREX
    st.session_state.marex_copy_text = ""
    st.session_state.pop("marex_paste_error", None)
    if example:
        apply_marex_table(WORKBOOK_PASTE_EXAMPLE.splitlines()[1])
    else:
        st.session_state.pop("marex_paste_seed", None)
        st.session_state.pop("marex_applied_row", None)


def marex_table():
    st.subheader("Marex structure")
    st.caption("Click the first cell and paste one trade from Excel, with or without the headings. Edit any cell, then select Fill pricer.")
    columns = st.session_state.get("marex_grid_columns", MAREX)
    base_row = st.session_state.get("marex_grid_row", [""] * len(columns))
    # Leave a second editable row so the copied Excel headings and trade both fit.
    grid = st.data_editor(
        pd.DataFrame([base_row, [""] * len(columns)], columns=columns), key=f"marex-grid-{st.session_state.get('marex_grid_revision', 0)}",
        hide_index=True, width="stretch", height=132, num_rows="fixed",
        column_config={c: st.column_config.TextColumn(c, width=max(115, 9 * len(c) + 32)) for c in columns},
    ).fillna("")
    text = grid_text(grid)
    with st.container(horizontal=True):
        if st.button("Fill pricer"):
            apply_marex_table(text)
        st.button("Use workbook example", on_click=reset_marex_table, args=(True,))
        st.button("Clear table", on_click=reset_marex_table)
    with st.expander("Paste copied text"):
        st.text_area("Headings and trade values", key="marex_copy_text",
                     help="Paste tab-separated Excel cells or the headings followed by one value per line.")
        st.button("Fill from text", on_click=apply_copied_text)
    if error := st.session_state.get("marex_paste_error"):
        st.error(error)
    elif "marex_paste_seed" in st.session_state and text != st.session_state.marex_applied_row:
        st.info("Select Fill pricer to apply your table edits.")


def render_converter():
    st.title("Pricer")
    options = ["Pricer to Hedge Fund format", "Pricer to Marex format"]
    route = st.radio("Conversion", options, horizontal=True)
    target = "Jane Street" if route == options[0] else "Marex"

    marex_table()
    if "marex_paste_seed" in st.session_state:
        seed = st.session_state.marex_paste_seed
        st.caption("The pasted terms are loaded below. Edit any field before exporting.")
        render_pricer_form([seed], f"marex-paste-{st.session_state.marex_paste_revision}", target, pasted=True)
        return

    with st.expander("Import a trade file"):
        uploaded = st.file_uploader("Upload a pricer file", type=["csv", "tsv", "xlsx", "xlsm"],
                                    key="upload-Pricer")
        spread_unit = "Basis points"
        if uploaded is not None:
            spread_unit = st.selectbox("Units for unmarked swap spreads", ["Basis points", "Percentage points"],
                                       help="An explicit % always means percent.", key="spread-Pricer")
    preview_file = None
    if uploaded is None and st.query_params.get("payoff") == "1":
        preview_file = os.environ.get("PRICING_PREVIEW_FILE")
    manual = uploaded is None and not preview_file
    if manual:
        with st.expander("Trade setup"):
            a, b = st.columns(2)
            starters = ["Blank trade", "Synthetic example"]
            supplied = os.environ.get("PRICING_TERMS_FILE")
            if supplied:
                starters.append("Supplied payoff")
            initial = 2 if supplied and st.query_params.get("terms") == "1" else int(st.query_params.get("example") == "1")
            starter = a.selectbox("Starting values", starters, key="starter-Pricer", index=initial)
            count = b.number_input("Number of trades", min_value=1, max_value=50, value=1, key="count-Pricer")
        example = example_trade() if starter == "Synthetic example" else {}
        if starter == "Supplied payoff":
            path = Path(supplied)
            try:
                _, (example,) = read_input(path.read_bytes(), path.name)
            except (OSError, ValueError) as exc:
                st.error(f"Could not load the payoff terms. {exc}")
                return
        records = [example if i == 0 else {} for i in range(count)]
        identity = f"manual-Pricer-{starter}"
        render_pricer_form(records, identity, target)
        return

    try:
        if uploaded is not None:
            raw, name = uploaded.getvalue(), uploaded.name
        else:
            path = Path(preview_file)
            raw, name = path.read_bytes(), path.name
        detected, records = read_input(raw, name)
    except Exception as exc:
        st.error(f"Could not read this file. {exc}")
        return
    if detected != "Pricer":
        st.warning("This file uses the Marex layout. Upload the original pricer file.")
        return
    identity = hashlib.sha256(raw).hexdigest()
    st.caption(f"{name} | {len(records)} trade(s)")
    with st.expander("Original source fields"):
        st.dataframe(pd.DataFrame(records).T, width="stretch")

    notes = []
    direct_js = target == "Jane Street"
    mapper = pricer_to_js if direct_js else pricer_to_marex
    prepared = []
    for i, source in enumerate(records, 1):
        try:
            try:
                row, messages = mapper(source, spread_unit)
            except CouponFrequencyRequired:
                period = st.selectbox(f"Coupon frequency for trade {i}", list(FREQUENCIES.values()),
                                      index=None, key=f"import-coupon-{identity}-{i}")
                if period is None:
                    return
                row, messages = mapper({**source, "Frequency": period}, spread_unit)
            notes.extend(f"Trade {i} · {m}" for m in messages)
            prepared.append(row)
        except ValueError as exc:
            st.error(f"Trade {i} · {exc}")
            return

    if direct_js:
        groups = PRICER_GROUPS
    else:
        st.caption("Enter percentages in points (0.5 means 0.5%). A step of −2 moves a 100% barrier to 98%.")
        groups = [("Structure and underlyings", MAREX[:14]), ("Autocall and coupon", MAREX[14:24]),
                  ("Downside", MAREX[24:])]
    if notes:
        with st.expander("Mapping notes", expanded=True):
            for message in notes:
                st.write(message)
    # Keep edits when the user changes layout or adds a trade. The editor needs
    # a stable base frame while mounted because Streamlit applies cell deltas to it.
    draft_id = (identity, "Pricer", target, spread_unit)
    drafts = st.session_state.setdefault("pricing_drafts", {})
    draft = drafts.setdefault(draft_id, {})
    view = (draft_id, target, spread_unit, len(prepared))
    if st.session_state.get("pricing_view") != view:
        st.session_state.pricing_view = view
        st.session_state.pricing_base = [{**r, **draft.get(i, {})} for i, r in enumerate(prepared)]
    with st.expander("Edit mapped terms"):
        edited = edit_terms(st.session_state.pricing_base, groups, repr(view))
    for i, r in enumerate(edited):
        draft.setdefault(i, {}).update(r)
    errors = []
    validate = validate_js if direct_js else validate_marex
    for i, row in enumerate(edited, 1):
        try:
            validate(row)
        except (ValueError, ArithmeticError, RuntimeError) as exc:
            errors.append(f"Trade {i}: {exc}")
    st.subheader("Export preview")
    if errors:
        for msg in errors:
            st.info(msg)
        return
    show_exports(edited, target, notes, identity)


def render_pricer_form(seeds, identity, target, *, pasted=False):
    rows = st.session_state.setdefault("manual_pricer_rows", {}).setdefault(identity, {})
    active = 0
    if len(seeds) > 1:
        active = st.selectbox("Trade to edit", range(len(seeds)), format_func=lambda i: f"Trade {i+1}",
                              key=f"{identity}-selected")
    # Streamlit releases widgets when a different trade or workspace is open.
    # Restore the exact choices, including whether an issue date was automatic.
    prefix = f"{identity}-{active}-"
    saved = st.session_state.setdefault("pricer_form_inputs", {}).setdefault((identity, active), {})
    for key, value in saved.items():
        if key not in st.session_state:
            st.session_state[key] = value
    with st.container(width=900):
        rows[active] = trade_form(seeds[active], prefix[:-1], pasted=pasted)
    saved.update({k: v for k, v in st.session_state.items() if k.startswith(prefix)})
    ready = []
    errors = []
    for i, seed in enumerate(seeds):
        row = rows.get(i, seed).copy()
        try:
            for field in ("Autocall Step Down/Up (%)", "Coupon Step Down/Up (%)"):
                row[field] = normalise_barrier_step(row.get(field, ""), field)
            if target == "Jane Street":
                if pasted:
                    needed = ["Strike Date", "Basket Type"]
                    if row["Autocall (Yes/No)"] == "Yes" and not is_barrier_schedule(row["Autocall Step Down/Up (%)"]):
                        needed.append("Autocall Trigger Level (%)")
                    require(row, *needed)
                result = to_jane_street(row, "Basis points")
                validate_js(result)
            else:
                result = project(row, MAREX)
                if result["Coupon Type"] and result["Coupon Type"] != "None" and not result["Coupon p.a. (%)"]:
                    raise ValueError("Enter the annual coupon or choose Coupon under Solve for.")
                if result["Coupon p.a. (%)"] == "Solve":
                    result["Coupon p.a. (%)"] = ""
                validate_marex(result)
            ready.append(result)
        except (ValueError, ArithmeticError, RuntimeError) as exc:
            errors.append(f"Trade {i+1}: {exc}")
    st.subheader("Export preview")
    if errors:
        for message in errors:
            st.info(message)
        return
    show_exports(ready, target, [], identity)


def show_exports(ready, target, notes, identity):
    grid = output_grid(ready, target)
    if target == "Jane Street":
        frame = pd.DataFrame(grid, columns=["Field", *(f"Trade {i+1}" for i in range(len(ready)))])
    else:
        frame = pd.DataFrame(grid[1:], columns=grid[0])
    st.dataframe(frame, hide_index=True, width="stretch", height=min(440, 38 + len(frame) * 35))
    csv_data, excel_data = file_bytes(grid, target)
    name = "jane_street_pricing" if target == "Jane Street" else "marex_trades"
    if notes and not st.checkbox("I reviewed the mapping notes and the output terms.",
                                 key=f"review-{identity}-{hashlib.sha256(csv_data).hexdigest()}"):
        return
    a, b = st.columns(2)
    a.download_button("Download Excel", excel_data, name + ".xlsx",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    b.download_button("Download CSV", csv_data, name + ".csv", "text/csv")
