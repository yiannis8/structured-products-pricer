# Structured Products Pricer

A Streamlit app for preparing structured-product pricing requests. Enter a trade once or import a pricer file, review the output, then download an Excel or CSV file in either the Jane Street hedge fund layout or the Marex layout. The Trade email workspace also prepares Outlook drafts.

## Run locally

Use Python 3.12. From the repository directory on Windows, run

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

Open the local URL printed by Streamlit. Under **Trade setup**, choose **Synthetic example** to try a complete trade. The **Underlyings** selector searches the bundled catalogue by name or Bloomberg ticker.

## Paste a Marex structure

In **Pricer**, paste the headings and values from Excel or an email table into **Marex structure**, then select **Fill pricer**. Headings can appear in any order. Use **Trade row to load** when a table contains several quotes. **Paste copied text** also accepts field/value pairs or a single trade copied as a list of headings followed by values. For a workbook row without headings, select **Use workbook example** and replace its second row.

## Payment conventions

The form derives coupons per observation from the annual coupon and observation frequency. Settlement offset, payment lag and swap lookback default to five business days. Swap payments follow the observation frequency unless you select a different frequency or enter explicit payment dates.

## Tests

```powershell
.\.venv\Scripts\python.exe -m unittest -v
```
