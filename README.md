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

Copy the headings and one trade from the Autocall Converter worksheet. Click the first cell in the **Marex structure** table at the top of Pricer, paste the cells, edit any values, and select **Fill pricer**. You can also copy a single row from A to AB, keeping all 28 cells. **Use workbook example** fills the form with the example from the worksheet. Complete any missing terms and review either export layout.

## Payment conventions

The form derives coupons per observation from the annual coupon and observation frequency. Settlement offset, payment lag and swap lookback default to five business days. Swap payments follow the observation frequency unless you select a different frequency or enter explicit payment dates.

## Tests

```powershell
.\.venv\Scripts\python.exe -m unittest -v
```
