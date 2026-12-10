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

## Payment conventions

The form derives coupons per observation from the annual coupon and observation frequency. Settlement offset, payment lag and swap lookback default to five business days. Swap payments follow the observation frequency unless you select a different frequency or enter explicit payment dates.

## Tests

```powershell
.\.venv\Scripts\python.exe -m unittest -v
```
