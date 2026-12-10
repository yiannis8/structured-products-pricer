from __future__ import annotations

import hashlib
import os
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from pricer_form import trade_form
from pricing_converter import (
    CouponFrequencyRequired, PASTE_COLUMNS, SOURCE_INFO, FREQUENCIES, FUNDING_DEFAULTS, JS, MAREX, file_bytes, output_grid, pricer_to_js, pricer_to_marex,
    check_source_terms, frequency, is_barrier_schedule, marex_paste_record, marex_paste_records, normalise_barrier_step, project, read_input, require, to_jane_street, validate_js, validate_marex,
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

CLIPBOARD_JS = Path(__file__).with_name("marex_clipboard.js").read_text(encoding="utf-8")


def grid_text(frame):
    populated = frame.loc[frame.ne("").any(axis=1)]
    last = populated.ne("").any(axis=0).to_numpy().nonzero()[0]
    if not len(last):
        return ""
    return populated.iloc[:, :last[-1]+1].to_csv(index=False, header=False, sep="\t", lineterminator="\n").rstrip("\n")


def apply_source_row(record):
    try:
        seed = marex_paste_record(record)
    except ValueError as error:
        st.session_state.marex_paste_error = str(error)
        return
    st.session_state.marex_paste_seed = seed
    st.session_state.marex_paste_revision = st.session_state.get("marex_paste_revision", 0) + 1
    st.session_state.pop("marex_paste_error", None)


def apply_marex_table(text, *, replace_grid=False, stage_only=False):
    st.session_state.pop("marex_pending", None)
    st.session_state.pop("marex_loaded_index", None)
    try:
        records = marex_paste_records(text, workbook_row=False)
    except ValueError as error:
        st.session_state.marex_paste_error = str(error)
        return
    if replace_grid:
        frame = pd.DataFrame(records).fillna("")
        st.session_state.marex_grid_cells = [frame.columns.tolist(), *frame.values.tolist()]
        st.session_state.marex_grid_revision = st.session_state.get("marex_grid_revision", 0) + 1
        text = grid_text(pd.DataFrame(st.session_state.marex_grid_cells))
    st.session_state.pop("marex_paste_error", None)
    if stage_only:
        st.session_state.pop("marex_applied_row", None)
        return
    st.session_state.marex_applied_row = text
    if len(records) == 1:
        apply_source_row(records[0])
    else:
        st.session_state.marex_pending = records
        st.session_state.pop("marex_selected_row", None)


def apply_selected_row():
    apply_source_row(st.session_state.marex_pending[st.session_state.marex_selected_row])
    if "marex_paste_error" not in st.session_state:
        st.session_state.marex_loaded_index = st.session_state.marex_selected_row


def reset_marex_table(example=False):
    st.session_state.marex_grid_revision = st.session_state.get("marex_grid_revision", 0) + 1
    for key in ("marex_grid_cells", "marex_paste_error", "marex_paste_seed", "marex_pending", "marex_applied_row"):
        st.session_state.pop(key, None)
    st.session_state.marex_copy_text = ""
    if example:
        apply_marex_table(WORKBOOK_PASTE_EXAMPLE, replace_grid=True)


def marex_table():
    st.subheader("Marex structure")
    st.caption("Paste the headings and trade rows into the first cell in any column order. For a values-only workbook row, load the workbook example and replace the second row.")
    capture = st.components.v2.component("marex_clipboard", js=CLIPBOARD_JS)
    pasted = capture(data=PASTE_COLUMNS, key="marex_range_paste", on_table_change=lambda: None)
    if pasted.table:
        apply_marex_table(pasted.table, replace_grid=True, stage_only=True)
    cells = st.session_state.get("marex_grid_cells", [[], []])
    width = max(len(PASTE_COLUMNS), max(map(len, cells)))
    columns = [get_column_letter(i + 1) for i in range(width)]
    grid = st.container(key="marex_paste_grid").data_editor(
        pd.DataFrame([row + [""] * (width - len(row)) for row in cells], columns=columns),
        key=f"marex-grid-{st.session_state.get('marex_grid_revision', 0)}",
        hide_index=True, width="stretch", height=180, num_rows="dynamic",
        column_config={c: st.column_config.TextColumn(c, width="medium") for c in columns},
    ).fillna("")
    text = grid_text(grid)
    with st.container(horizontal=True):
        if st.button("Fill pricer"):
            apply_marex_table(text)
        st.button("Use workbook example", on_click=reset_marex_table, args=(True,))
        st.button("Clear table", on_click=reset_marex_table)
    with st.expander("Paste copied text"):
        st.text_area("Headings and trade values", key="marex_copy_text",
                     help="Paste a table with headings across the top, field/value pairs down the side, or a single trade with all headings followed by its values.")
        st.button("Fill from text", on_click=lambda: apply_marex_table(st.session_state.marex_copy_text, replace_grid=True))
    selection_pending = False
    if pending := st.session_state.get("marex_pending"):
        def row_label(i):
            fields = ["Reference ID", "Structure", "Currency", "Tenor (m)", "Coupon Type"]
            terms = project(pending[i], fields)
            if terms["Tenor (m)"]:
                terms["Tenor (m)"] += "m"
            return " | ".join([f"Row {i+1}", *(v for v in terms.values() if v)])
        selected = st.selectbox("Trade row to load", range(len(pending)), key="marex_selected_row", format_func=row_label)
        selection_pending = selected != st.session_state.get("marex_loaded_index")
        st.button("Load selected row", on_click=apply_selected_row)
    unapplied = bool(text or "marex_paste_seed" in st.session_state) and text != st.session_state.get("marex_applied_row")
    if error := st.session_state.get("marex_paste_error"):
        st.error(f"Table was not applied. {error}")
    elif unapplied:
        st.info("Select Fill pricer to apply your table edits.")
    return bool(selection_pending or st.session_state.get("marex_paste_error") or unapplied)


def render_converter():
    st.title("Pricer")
    options = ["Pricer to Hedge Fund format", "Pricer to Marex format"]
    route = st.radio("Conversion", options, horizontal=True)
    target = "Jane Street" if route == options[0] else "Marex"

    pending = marex_table()
    if "marex_paste_seed" in st.session_state:
        seed = st.session_state.marex_paste_seed
        for key in SOURCE_INFO:
            if seed.get(key):
                st.text(f"{key}: {seed[key]}")
        st.caption("The pasted terms are loaded below. Edit any field before exporting.")
        render_pricer_form([seed], f"marex-paste-{st.session_state.marex_paste_revision}", target, pasted=True, pending=pending)
        return

    if pending:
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


def render_pricer_form(seeds, identity, target, *, pasted=False, pending=False):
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
    if pending:
        return
    ready = []
    errors = []
    for i, seed in enumerate(seeds):
        row = rows.get(i, seed).copy()
        try:
            check_source_terms(seed)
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
                if row.get("Autocall observation interval (m)"):
                    standard = int(row["Tenor (m)"]) if row["Frequency"] == "In Fine" else frequency(row["Frequency"])
                    if int(row["Autocall observation interval (m)"]) != standard:
                        raise ValueError("The Marex layout has a single frequency field. A separate autocall interval requires explicit payoff terms.")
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
