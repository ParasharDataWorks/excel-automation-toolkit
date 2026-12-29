# Excel Automation Toolkit
**Parashar DataWorks · Naman Parashar**

Combine sales exports, inspect repeated records and deliver a formatted Excel workbook. Runs locally using Python, pandas, Streamlit, Plotly, openpyxl and XlsxWriter.

## Start on Windows
Extract the ZIP first. Use Python 3.12 with Python on PATH. Double-click Start.bat and allow time for the first online install. If prompted for an optional email, press Enter. Keep the terminal open. If the browser does not open, follow the localhost link printed there. Press Ctrl+C to stop.

## Manual setup
From this directory, using Python 3.12 in an activated virtual environment, run

    python -m pip install -r requirements.txt
    python -m streamlit run app.py --server.address localhost --browser.gatherUsageStats false

Run `python test_toolkit.py` to check the demo and regenerate Sample-report.xlsx.

## 60-second demo
1. Start with Sample sales. Two fictional exports have 52 rows together. Four orders overlap.
2. Select Removed rows to inspect the four repeated orders. Switch off duplicate removal to see all 52, then restore it.
3. Keep blanks preserves 48 records. Six have no channel. Drop incomplete rows reduces the result to 42. Choose Keep blanks again to avoid losing valid orders.
4. Switch Group by from City to Product. The bars count records, not revenue. Download the workbook and show the chart and the two filterable sheets.
5. To demonstrate an upload, select Upload files and choose both Sales-A.xlsx and Sales-B.xlsx.

## Data rules
Use trusted, flat XLSX tables (first sheet) or UTF-8 CSVs. Supply one header row with unique names. Names must match after trimming, in any order. Limit inputs to 10 MB combined, 50,000 parsed rows and 100 columns. Use small files for interactive demos. CSV fields remain text. Excel IDs should be stored as text to preserve leading zeros. Excel formula cells require cached results. Formatting, formulas, macros and other sheets are not copied. Dates export as ISO text.

Trimming runs before exact whole-row duplicate removal, which keeps the first occurrence. Blank handling runs last. Removed rows includes both duplicates and any dropped incomplete records after trimming. Leave the original files intact for comparison. The dashboard previews 200 rows per tab and charts the ten most common groups. Do not share the report without checking the removed records for sensitive data.

## Public demo
Use fictional or anonymised data only. On a hosted instance, uploaded files are processed on the server. For confidential records, use a local installation and follow your data policies. Each XLSX must be under 50 MB unpacked.

## Deployment
Use Streamlit Community Cloud with main, app.py and Python 3.12. No API keys required.

[Parashar DataWorks on LinkedIn](https://www.linkedin.com/company/parashar-dataworks/) · [Streamlit](https://docs.streamlit.io/) · [pandas](https://pandas.pydata.org/docs/)
