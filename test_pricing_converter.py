import io
import unittest

from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from converter_page import WORKBOOK_PASTE_EXAMPLE, example_trade
from pricing_converter import (
    JS, MAREX, check_source_terms, file_bytes, output_grid, parse_marex_paste, pricer_to_js, pricer_to_marex, read_input,
    to_jane_street, validate_js,
)


class ConverterTests(unittest.TestCase):
    def build(self, **overrides):
        return to_jane_street({**example_trade(), **overrides}, "Basis points")

    def test_units_schedules_and_spread(self):
        r = self.build(**{"Coupon p.a. (%)": "0.5%", "Autocall Step Down/Up (%)": "-0.5"})
        self.assertEqual(r["Coupons per observation"], "0.125%")
        self.assertEqual(r["KO Barrier"], "100%, 99.5%")
        self.assertEqual(r["Swap Spread"], "0.15%")
        self.assertEqual(r["Direction"], "Marex receives")
        self.assertEqual(r["KO Dates"], "06-Jul-27, 06-Oct-27")
        self.assertTrue(r["Coupon Dates"].endswith(r["Maturity Date"]))
        validate_js(r)

    def test_business_day_lag_and_holiday_end_of_month(self):
        r = self.build(**{"Strike Date": "2027-02-28", "Tenor (m)": "6",
                          "First Observation in (m)": "3", "Swap payment frequency (m)": "6",
                          "Payment lag (business days)": "2"})
        self.assertEqual(r["Reference Date"], "26-Feb-27")
        self.assertEqual(r["Swap Pay Dates"], "30-Aug-27")
        holiday = self.build(**{"Strike Date": "2027-07-05"})
        self.assertEqual(holiday["Reference Date"], "06-Jul-27")

    def test_inconsistent_and_unrepresentable_terms(self):
        for overrides in [
            {"Autocall (Yes/No)": "No"}, {"Autocall Step Down/Up (%)": "100/99/98"},
            {"Downside Leverage (%)": "130"}, {"Capital Protected Level (%)": "90"},
            {"Coupon p.a. (%)": "bad"}, {"Currency": "ZZZ"}, {"Issue Date": ""},
        ]:
            with self.subTest(overrides=overrides), self.assertRaises(ValueError):
                self.build(**overrides)

    def test_noncallable_option(self):
        r = self.build(**{"Format": "Option", "Rates Curve Index": "", "Issuer / Spread": "",
                          "Structure": "BRC", "Autocall (Yes/No)": "No", "First Observation in (m)": "",
                          "Autocall Trigger Level (%)": "", "Autocall Step Down/Up (%)": ""})
        self.assertEqual(r["KO Barrier"], "NA")
        self.assertFalse(r["KO Dates"])
        self.assertFalse(r["Swap Pay Dates"])
        validate_js(r)

    def test_quote_request_can_have_unsolved_coupon(self):
        self.assertEqual(self.build(**{"Coupon p.a. (%)": "Solve"})["Coupons per observation"], "NA")

    def test_both_downloads_reimport_two_trades_with_dates_and_typed_numbers(self):
        r = self.build()
        s = self.build(**{"Trade name": "Second trade", "Coupon p.a. (%)": "0.5"})
        grid = output_grid([r, s], "Jane Street")
        self.assertEqual([line[0] for line in grid], JS)
        csv_out, excel_out = file_bytes(grid, "Jane Street")
        for data, suffix in ((csv_out, ".csv"), (excel_out, ".xlsx")):
            kind, records = read_input(data, "trades" + suffix)
            self.assertEqual(kind, "Pricer")
            self.assertEqual(len(records), 2)
            self.assertEqual(records[0]["KO Dates"], r["KO Dates"])
            self.assertEqual(records[1]["Coupons per observation"], "0.125%")
            self.assertEqual(records[1]["Trade name"], "Second trade")
        book = load_workbook(io.BytesIO(excel_out))
        self.assertEqual(book.active["B9"].value, 1000000)
        self.assertEqual(book.active["B24"].value, 0.02)
        book.close()

    def test_marex_template_with_hidden_sheet_and_preamble(self):
        book = Workbook()
        book.active.sheet_state = "veryHidden"
        ws = book.create_sheet("Autocall Converter")
        ws.append(["", "", "Convert"])
        ws.append(MAREX)
        ws.append([example_trade().get(k) for k in MAREX])
        buf = io.BytesIO()
        book.save(buf)
        kind, records = read_input(buf.getvalue(), "source.xlsm")
        self.assertEqual(kind, "Marex")
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["Reoffer / Upfront (%)"], "-0.5")

    def test_pricer_to_marex_preserves_bid_alongside_coupon(self):
        raw = self.build()
        raw["Bid"] = "-0.25%"
        fields, notes = pricer_to_marex(raw, "Basis points")
        self.assertEqual(fields["Coupon p.a. (%)"], "8")
        self.assertEqual(fields["Reoffer / Upfront (%)"], "-0.25")
        self.assertEqual(fields["Issuer / Spread"], "15")
        self.assertEqual(fields["Downside Leverage (%)"], "100")
        self.assertTrue(any("sign" in msg for msg in notes))
        csv_out, _ = file_bytes(output_grid([fields], "Marex"), "Marex")
        self.assertEqual(read_input(csv_out, "out.csv"), ("Marex", [fields]))

    def test_row_and_column_inputs_retain_every_trade(self):
        for raw in [b"Currency,Size,Assets\nUSD,10,SPX\nEUR,20,SX5E",
                    b",First,Second\rCurrency,USD,EUR\rSize,10,20\rAssets,SPX,SX5E"]:
            kind, rows = read_input(raw, "source.csv")
            self.assertEqual(kind, "Pricer")
            self.assertEqual([r["Size"] for r in rows], ["10", "20"])
        with self.assertRaisesRegex(ValueError, "more values"):
            read_input(b"Size,Assets\n10,SPX,SX5E", "bad.csv")
        with self.assertRaisesRegex(ValueError, "Duplicate"):
            read_input(b"Size,Assets,Size\n10,SPX,20", "bad.csv")

    def test_separate_schedule_anchor_final_autocall_and_explicit_swap_dates(self):
        r = self.build(**{"Strike Date": "2027-01-04", "Issue Date": "2027-01-14",
                          "Schedule start date": "2027-01-14", "Autocall at maturity (Yes/No)": "Yes",
                          "Swap Pay Dates": "22-Jul-27, 24-Jan-28", "Swap payment frequency (m)": "",
                          "Payment lag (business days)": "", "Reoffer / Upfront (%)": "-1.25"})
        validate_js(r)
        self.assertEqual(r["Bid"], "-1.25%")
        self.assertEqual(r["Reference Date"], "04-Jan-27")
        self.assertEqual(r["Maturity Date"], "14-Jan-28")
        self.assertEqual(r["KO Dates"], "14-Jul-27, 14-Oct-27, 14-Jan-28")
        self.assertEqual(r["KO Barrier"], "100%, 98%, 96%")
        self.assertEqual(r["Swap Pay Dates"], "22-Jul-27, 24-Jan-28")
        fields, notes = pricer_to_marex(r, "Basis points")
        self.assertEqual(fields["Tenor (m)"], "12")
        self.assertEqual(fields["First Observation in (m)"], "6")
        self.assertTrue(any("issue-date roll" in n for n in notes))

        r["Issue Date"] = "05-Jan-27"
        fields, notes = pricer_to_marex(r, "Basis points")
        self.assertEqual(fields["Tenor (m)"], "")
        self.assertFalse(any("issue-date roll" in n for n in notes))

    def test_shift_heading_read_compatibility_and_literal_csv_round_trip(self):
        source = self.build()
        for spelling in ("Swap Observation Shift", "Swap Observations Shift"):
            with self.subTest(spelling=spelling):
                original = source.copy()
                original[spelling] = original.pop("Swap Observation Shift")
                fields, notes = pricer_to_js(original, "Basis points")
                self.assertFalse(notes)
                validate_js(fields)
                self.assertEqual(fields, source)
                csv_out, _ = file_bytes(output_grid([fields], "Jane Street"), "Jane Street")
                self.assertIn(b"Swap Observation Shift,With", csv_out)
                self.assertEqual(read_input(csv_out, "out.csv")[1], [source])
        with self.assertRaisesRegex(ValueError, "Conflicting"):
            pricer_to_js({**source, "Swap Observations Shift": "Without"}, "Basis points")

    def test_live_preview_and_existing_csv_import(self):
        at = AppTest.from_file("app.py", default_timeout=25)
        at.query_params.update({"tool": "converter", "example": "1"})
        at.run()
        self.assertFalse(at.exception)
        self.assertEqual(len(at.get("download_button")), 2)
        routes = next(r for r in at.radio if r.label == "Conversion")
        self.assertEqual(routes.options, ["Pricer to Hedge Fund format", "Pricer to Marex format"])
        routes.set_value("Pricer to Marex format")
        at.run()
        from pathlib import Path
        sample = Path(__file__).with_name("synthetic_multi_trade.csv")
        at.file_uploader[0].upload(sample.name, sample.read_bytes(), "text/csv").run()
        self.assertFalse(at.exception)
        self.assertTrue(any("2 trade" in c.value for c in at.caption))
        at.checkbox[0].check().run()
        self.assertEqual(len(at.get("download_button")), 2)

    def test_annual_coupon_form_reprices_schedule_and_keeps_terms_across_routes(self):
        at = AppTest.from_file("app.py", default_timeout=30)
        at.query_params.update({"tool": "pricer", "example": "1"})
        at.run()
        def select(label):
            return next(w for w in at.selectbox if w.label == label)
        def number(label):
            return next(w for w in at.number_input if w.label == label)
        def hedge_fields():
            return dict(at.dataframe[-1].value.values.tolist())

        number("Coupon per annum (%)").set_value(10.0).run()
        self.assertEqual(hedge_fields()["Coupons per observation"], "2.5%")
        select("Observation frequency").set_value("Semi Annually").run()
        fields = hedge_fields()
        self.assertEqual(fields["Coupons per observation"], "5%")
        self.assertEqual(len(fields["Coupon Dates"].split(",")), 2)
        self.assertEqual(len(at.get("data_editor")), 0)
        next(r for r in at.radio if r.label == "Conversion").set_value("Pricer to Marex format").run()
        marex = at.dataframe[-1].value.iloc[0]
        self.assertEqual(marex["Coupon p.a. (%)"], "10")
        self.assertEqual(marex["Frequency"], "Semi Annually")
        self.assertEqual(len(at.get("data_editor")), 0)
        next(r for r in at.radio if r.label == "Conversion").set_value("Pricer to Hedge Fund format").run()
        self.assertEqual(hedge_fields(), fields)
        select("Coupon type").select("None").run()
        self.assertFalse(any(n.label == "Coupon per annum (%)" for n in at.number_input))
        self.assertEqual(hedge_fields()["Coupon Dates"], "")

    def test_swap_payment_frequency_follows_observations_until_overridden(self):
        at = AppTest.from_file("app.py", default_timeout=30)
        at.query_params.update({"tool": "pricer", "example": "1"})
        at.run()

        def payments():
            self.assertFalse(at.exception)
            return dict(at.dataframe[-1].value.values.tolist())["Swap Pay Dates"].split(", ")

        self.assertEqual(len(payments()), 4)
        next(w for w in at.selectbox if w.label == "Observation frequency").select("Semi Annually").run()
        self.assertEqual(payments(), ["13-Jul-27", "13-Jan-28"])
        next(w for w in at.checkbox if w.label == "Override swap payment frequency").check().run()
        next(w for w in at.number_input if w.label == "Swap payment frequency (months)").set_value(3).run()
        self.assertEqual(len(payments()), 4)
        next(w for w in at.selectbox if w.label == "Observation frequency").select("Monthly").run()
        self.assertEqual(len(payments()), 4)
        next(w for w in at.checkbox if w.label == "Override swap payment frequency").uncheck().run()
        self.assertEqual(len(payments()), 12)

    def test_imported_annual_rate_uses_frequency_and_preserves_explicit_amounts(self):
        raw = self.build()
        raw["Annual coupon"] = "0.5%"
        raw["Coupons per observation"] = ""
        fields, _ = pricer_to_js(raw, "Basis points")
        self.assertEqual(fields["Coupons per observation"], "0.125%")
        raw["Coupons per observation"] = "1%, 2%, 3%, 4%"
        fields, _ = pricer_to_js(raw, "Basis points")
        self.assertEqual(fields["Coupons per observation"], raw["Coupons per observation"])

    def test_marex_clipboard_with_or_without_headings(self):
        header, row = WORKBOOK_PASTE_EXAMPLE.splitlines()
        expected = parse_marex_paste(WORKBOOK_PASTE_EXAMPLE)
        self.assertEqual(parse_marex_paste(row), expected)
        self.assertEqual(expected["Frequency"], "Quarterly")
        self.assertEqual(expected["Autocall Trigger Level (%)"], "")
        self.assertEqual(expected["Basket Type"], "")
        formatted = row.replace("1000000", "1,000,000").replace("-1.2", "-1.2%")
        self.assertEqual(parse_marex_paste(header + "\r\n" + formatted), expected)
        with self.assertRaisesRegex(ValueError, "28 cells"):
            parse_marex_paste(row.replace("\t\t", "\t", 1))
        with self.assertRaisesRegex(ValueError, "one Marex structure"):
            parse_marex_paste(WORKBOOK_PASTE_EXAMPLE + "\n" + row)
        with self.assertRaisesRegex(ValueError, "Unsupported Format"):
            parse_marex_paste(row.replace("Swap", "Unrecognised"))

    def test_workbook_paste_fills_existing_form_and_keeps_edits(self):
        from datetime import date
        at = AppTest.from_file("app.py", default_timeout=30)
        at.query_params["tool"] = "pricer"
        at.run()
        def widget(widgets, label):
            return next(w for w in widgets if w.label == label)
        widget(at.button, "Use workbook example").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.multiselect[0].value, ["SSMI", "STOXX50E", "SPX"])
        self.assertEqual(widget(at.number_input, "Coupon per annum (%)").value, 12)
        self.assertIsNone(widget(at.number_input, "Autocall trigger (%)").value)
        self.assertIsNone(widget(at.selectbox, "Basket").value)
        self.assertFalse(at.get("download_button"))
        widget(at.radio, "Conversion").set_value("Pricer to Marex format").run()
        fields = at.dataframe[-1].value.iloc[0]
        self.assertEqual(fields["Size"], "1000000")
        self.assertEqual(fields["Downside Leverage (%)"], "125")
        self.assertEqual(fields["Autocall Trigger Level (%)"], "")
        self.assertEqual(fields["Reoffer / Upfront (%)"], "-1.2")
        widget(at.radio, "Conversion").set_value("Pricer to Hedge Fund format").run()
        widget(at.selectbox, "Basket").select("Worst-of")
        widget(at.date_input, "Initial fixing date").set_value(date(2027, 1, 6))
        widget(at.number_input, "Autocall trigger (%)").set_value(100.0).run()
        self.assertEqual(dict(at.dataframe[-1].value.values.tolist())["Coupons per observation"], "3%")
        self.assertEqual(len(at.get("download_button")), 2)
        grid_key = f"marex-grid-{at.session_state['marex_grid_revision']}"
        source = at.dataframe[0].value
        self.assertEqual(source.iloc[0, :len(MAREX)].tolist(), MAREX)
        size_col = source.columns[MAREX.index("Size")]
        self.assertEqual(source.iloc[1][size_col], "1000000")
        at.session_state[grid_key] = {"edited_rows": {1: {"B": "wrong"}}, "added_rows": [], "deleted_rows": []}
        widget(at.button, "Fill pricer").click().run()
        self.assertTrue(at.error)
        self.assertEqual(widget(at.number_input, "Autocall trigger (%)").value, 100)
        at.session_state[grid_key] = {"edited_rows": {1: {size_col: "2000000"}}, "added_rows": [], "deleted_rows": []}
        widget(at.button, "Fill pricer").click().run()
        self.assertEqual(widget(at.number_input, "Notional").value, 2000000)
        self.assertIsNone(widget(at.number_input, "Autocall trigger (%)").value)
        widget(at.button, "Clear table").click().run()
        self.assertFalse(at.exception)
        self.assertIsNone(widget(at.number_input, "Notional").value)

    def test_absolute_barriers_in_copied_text_and_excel_cells(self):
        headers = ["Structure", "Format", "Currency", "Bloomberg Ticker 1", "Bloomberg Ticker 2",
                   "Reoffer / Upfront (%)", "Tenor (m)", "Autocall (Yes/No)", "Frequency",
                   "Autocall Step Down/Up (%)", "Coupon Type", "Coupon Step Down/Up (%)", "Barrier Type"]
        values = ["Autocallable & BRC", "Swap", "EUR", "SX5E", "0.25", "36", "Yes", "Annual",
                  "100%/95%/90%", "Conditional", "85/80/75", "European"]
        expected = parse_marex_paste("\n".join(headers + values))
        self.assertEqual(expected["Bloomberg Ticker 2"], "")
        self.assertEqual(expected["Reoffer / Upfront (%)"], "0.25")
        self.assertEqual(expected["First Observation in (m)"], "12")
        self.assertEqual(expected["Autocall at maturity (Yes/No)"], "Yes")
        self.assertEqual(expected["Autocall Step Down/Up (%)"], "100/95/90")
        for row in (values, values[:4] + [""] + values[4:]):
            padded = ["\t".join(cells + [""] * (28 - len(cells))) for cells in (headers, row)]
            self.assertEqual(parse_marex_paste("\n".join(padded)), expected)
        with self.assertRaisesRegex(ValueError, "line up"):
            parse_marex_paste("\n".join(headers + values).replace("0.25", "25"))
        with self.assertRaisesRegex(ValueError, "Autocall Step"):
            parse_marex_paste("\n".join(headers + values).replace("95%", "invalid"))
        source = {**example_trade(), **{k: v for k, v in expected.items() if v},
                  "Coupon Trigger Level (%)": "", "Autocall Trigger Level (%)": ""}
        result = to_jane_street(source, "Basis points")
        self.assertEqual(result["KO Barrier"], "100%, 95%, 90%")
        self.assertEqual(result["Coupon Barrier"], "85%, 80%, 75%")
        self.assertEqual(result["KO Dates"], result["Coupon Dates"])
        with self.assertRaisesRegex(ValueError, "2 levels for 3 observations"):
            to_jane_street({**source, "Coupon Step Down/Up (%)": "85/80"}, "Basis points")

    def test_text_paste_applies_explicit_schedules_and_retains_extra_fields_in_grid(self):
        headers, row = [line.split("\t") for line in WORKBOOK_PASTE_EXAMPLE.splitlines()]
        headers += ["Strike Date", "Basket Type"]
        row += ["2027-01-06", "Best-of"]
        for field, value in {"First Observation in (m)": "3", "Tenor (m)": "12",
                             "Autocall Step Down/Up (%)": "100/92/84/76",
                             "Coupon Type": "Conditional", "Coupon Trigger Level (%)": "",
                             "Coupon Step Down/Up (%)": "90/85/80/75", "Memory": "Yes"}.items():
            row[headers.index(field)] = value
        at = AppTest.from_file("app.py", default_timeout=30)
        at.query_params["tool"] = "pricer"
        at.run()
        at.text_area(key="marex_copy_text").set_value("\n".join(headers + row))
        for button in ("Fill from text", "Fill pricer"):
            next(b for b in at.button if b.label == button).click().run()
            self.assertFalse(at.error)
            self.assertFalse(at.exception)
            self.assertEqual(len(at.get("download_button")), 2)
            hedge = dict(at.dataframe[-1].value.values.tolist())
            self.assertEqual(hedge["KO Barrier"], "100%, 92%, 84%, 76%")
            self.assertEqual(hedge["Coupon Barrier"], "90%, 85%, 80%, 75%")
            self.assertEqual(hedge["Basket Type"], "Best-of")
        next(r for r in at.radio if r.label == "Conversion").set_value("Pricer to Marex format").run()
        marex = at.dataframe[-1].value.iloc[0]
        self.assertEqual(marex["Coupon Step Down/Up (%)"], "90/85/80/75")
        self.assertEqual(marex["Autocall Step Down/Up (%)"], "100/92/84/76")

    def test_workbook_heading_and_trade_fit_in_grid_paste(self):
        at = AppTest.from_file("app.py", default_timeout=30)
        at.query_params["tool"] = "pricer"
        at.run()
        columns = at.dataframe[0].value.columns
        self.assertGreaterEqual(len(columns), len(MAREX))
        copied = [dict(zip(columns, reversed(line.split("\t")))) for line in WORKBOOK_PASTE_EXAMPLE.splitlines()]
        at.session_state["marex-grid-0"] = {"edited_rows": dict(enumerate(copied)), "added_rows": [], "deleted_rows": []}
        next(b for b in at.button if b.label == "Fill pricer").click().run()
        self.assertFalse(at.error)
        self.assertFalse(at.exception)
        self.assertEqual(at.multiselect[0].value, ["SSMI", "STOXX50E", "SPX"])

    def test_formatted_email_paste_preserves_embedded_blank_cells_and_zero(self):
        headings, values = [r.split("\t") for r in WORKBOOK_PASTE_EXAMPLE.splitlines()]
        values[headings.index("Issuer / Spread")] = "0"
        values[headings.index("Reoffer / Upfront (%)")] = "0"
        values[headings.index("Bloomberg Ticker 3")] = ""
        values[headings.index("Autocall Trigger Level (%)")] = "95"
        blocks = []
        width = 1
        for cell in [*(f"**{h}**" for h in headings), *values]:
            if not cell:
                width += 1
                continue
            marker = "|" + "   |" * (width - 1) + " &#x20;&#x20; |"
            separator = "|" + " - |" * (width - 1) + " ------------ |"
            blocks.append(f"{marker}\n{separator}\n\n{cell}")
            width = 1
        text = "\n\n".join(blocks)
        expected = parse_marex_paste("\t".join(headings) + "\n" + "\t".join(values))
        self.assertEqual(parse_marex_paste(text), expected)
        with self.assertRaisesRegex(ValueError, "incomplete cell"):
            parse_marex_paste(text.replace(" ------------ |", " --- | --- |", 1))

    def test_reordered_swap_terms_and_distinct_exercise_provisions(self):
        source = {**example_trade(), "Barrier Type": "Daily on Close", "Size": "2E+06",
                  "Status": "Success", "Reference ID": "TEST", "Stretch (bd)": "0",
                  "First Observation in (m)": "No Delay"}
        pairs = list(reversed(source.items()))
        across = "\n".join("\t".join(row) for row in zip(*pairs))
        expected = parse_marex_paste(across)
        self.assertEqual(parse_marex_paste("\n".join("\t".join(p) for p in pairs)), expected)
        self.assertEqual(parse_marex_paste("\n".join([*dict(pairs), *dict(pairs).values()])), expected)
        self.assertEqual(expected["First Observation in (m)"], "3")
        self.assertEqual(expected["Size"], "2000000")
        self.assertEqual(to_jane_street(expected, "Basis points")["KI Monitoring Type"], "Daily On Close")
        special = {**expected, "Autocall (Yes/No)": "Callable"}
        with self.assertRaisesRegex(ValueError, "issuer-callable"):
            to_jane_street(special, "Basis points")
        with self.assertRaisesRegex(ValueError, "numeric swap spread"):
            to_jane_street({**expected, "Issuer / Spread": "Example Bank"}, "Basis points")
        for field, value in (("Stretch (bd)", "5"), ("Memory Autocall", "Yes"), ("One Star Level", "90")):
            with self.subTest(field=field), self.assertRaisesRegex(ValueError, "source terms"):
                check_source_terms({**expected, field: value})

    def test_separate_autocall_interval_keeps_coupon_and_funding_dates(self):
        terms = {**example_trade(), "Tenor (m)": "24", "Frequency": "Semi Annually", "First Observation in (m)": "4",
                 "Autocall at maturity (Yes/No)": "Yes", "Autocall observation interval (m)": "4",
                 "Autocall Step Down/Up (%)": "100/95/90/85/80/75"}
        result = to_jane_street(terms, "Basis points")
        self.assertEqual(len(result["KO Dates"].split(", ")), 6)
        self.assertEqual(len(result["Coupon Dates"].split(", ")), 4)
        self.assertEqual(len(result["Swap Pay Dates"].split(", ")), 4)

    def test_selecting_a_swap_from_an_email_table_preserves_the_selected_issuer(self):
        first = {**example_trade(), "Warnings": "Check fixing", "Reference ID": "Sample A"}
        second = {**first, "Autocall (Yes/No)": "Callable", "Issuer / Spread": "Sample Bank", "Reference ID": "Sample B"}
        columns = list(reversed(first))
        text = "\n".join("\t".join(line) for line in (columns, [first[k] for k in columns], [second[k] for k in columns]))
        at = AppTest.from_file("app.py", default_timeout=30)
        at.query_params["tool"] = "pricer"
        at.run()
        at.text_area(key="marex_copy_text").set_value(text)
        next(b for b in at.button if b.label == "Fill from text").click().run()
        self.assertFalse(at.get("download_button"))
        at.selectbox(key="marex_selected_row").select(1)
        next(b for b in at.button if b.label == "Load selected row").click().run()
        self.assertTrue(any("issuer-callable" in i.value for i in at.info))
        next(r for r in at.radio if r.label == "Conversion").set_value("Pricer to Marex format").run()
        self.assertFalse(at.exception)
        marex = at.dataframe[-1].value.iloc[0]
        self.assertEqual(marex["Issuer / Spread"], "Sample Bank")
        self.assertEqual(marex["Autocall (Yes/No)"], "Callable")
        self.assertEqual(len(at.get("download_button")), 2)

    def test_old_workspace_link_opens_pricer_and_marex_inputs_are_rejected(self):
        at = AppTest.from_file("app.py", default_timeout=25)
        at.query_params.update({"tool": "marex", "example": "1"})
        at.run()
        self.assertFalse(at.exception)
        self.assertEqual(at.title[0].value, "Pricer")
        workspace = next(r for r in at.radio if r.label == "Workspace")
        self.assertEqual(workspace.options, ["Trade email", "Pricer"])
        cols = list(example_trade())
        marex, _ = file_bytes([cols, [example_trade()[k] for k in cols]], "Marex")
        at.file_uploader[0].upload("marex.csv", marex).run()
        self.assertIn("Upload the original pricer file", at.warning[0].value)
        self.assertFalse(at.get("download_button"))


if __name__ == "__main__":
    unittest.main()
