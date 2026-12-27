# Campaign Report Automation

Builds the report a marketing team sends every two weeks, from daily campaign data to a finished Excel file.

- Compares the last 14 days with the 14 before: clicks, cost, conversions, click-through rate, cost per conversion
- Writes the main findings as sentences at the top
- Flags unusual days by comparing each one with the previous 28. In the sample data it catches a tracking tag that stopped working

## Run it

```bash
pip install -r requirements.txt
python report.py --end 2026-11-29
pytest -q
```

Sample data is generated.

## Stack

Python (pandas), Excel (XlsxWriter)
