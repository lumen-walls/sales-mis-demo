# Sales MIS trend report (example)

A reusable sales MIS example: a downloadable Excel template with a populated sample report, plus a small web preview of the same fictional data.

**All figures are fictional example data**, clearly labelled in the interface and the workbook. They are not from a real client or company.

Live demo: https://lumen-walls.github.io/sales-mis-demo/

Excel file: [downloads/Palash-Sales-MIS-Example.xlsx](downloads/Palash-Sales-MIS-Example.xlsx)

## What it shows

- Totals for revenue, orders, units sold and average order value, compared with the previous period of the same length
- Daily and weekly trend charts
- Breakdowns by product, category, location, team member and channel
- A short written commentary for the sample period (what moved, whether the mid-November lift looks like a new run-rate, and what to watch next)
- An Excel workbook whose Dashboard, Daily, Weekly and breakdown sheets are formula-driven from a `SalesData` table, so a new CSV/Excel export can be pasted in and the report recalculates

## Data

CSV and a compact summary live in [`data/`](data/) and are documented in [`data/EXAMPLE-DATA.txt`](data/EXAMPLE-DATA.txt). Rebuild the workbook and CSV with:

```bash
python3 build_workbook.py
```

## Run locally

```bash
python3 -m http.server 8080
```

Then open http://localhost:8080/

## Note

This is a sample pack for layout and reuse. A live engagement would map the client's actual columns, keep the same one-click / paste-and-refresh design in Excel or Google Sheets, and optionally add a Power BI model if they already use it.
