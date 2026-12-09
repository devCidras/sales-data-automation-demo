<h1 align="center">🧹 Sales Data Cleanup & Reporting Automation</h1>

<p align="center">
  A Python script that turns a messy weekly sales export<br>
  into a clean Excel workbook and a one-page PDF report, in under a second.
</p>

<p align="center">
  <a href="sample-output/"><b>📂 See the sample output</b></a> ·
  <a href="#run-it-yourself">Run it yourself</a> ·
  <a href="#how-it-works">How it works</a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white">
  <img alt="pandas" src="https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white">
  <img alt="openpyxl" src="https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white">
  <img alt="matplotlib" src="https://img.shields.io/badge/matplotlib-11557C">
  <img alt="fpdf2" src="https://img.shields.io/badge/PDF-fpdf2-B30B00?logo=adobeacrobatreader&logoColor=white">
</p>

<p align="center">
  <img src="sample-output/sales_report_preview.png" width="620" alt="Preview of the generated one-page PDF sales report">
</p>

## The problem

A small business exports its sales data from a POS or invoicing system as a CSV or Excel file every week. The export is never quite clean:

- product names in different cases, with stray spaces (`" office chair "`, `"OFFICE CHAIR"`)
- dates in three different formats in the same file
- prices stored as text with currency symbols (`"89.90 EUR"`, `"€89.90"`)
- duplicate rows from re-exports
- missing fields and the occasional garbage row

Someone then spends 30–60+ minutes in Excel cleaning it up by hand before they can even see this month's revenue, top products or trends.

## The solution

The script takes the raw export and produces two files:

| Output | What's in it |
|---|---|
| 📗 **`processed_sales.xlsx`** | **Clean Data**: the validated, standardized dataset<br>**KPI Summary**: revenue, units sold, top products, revenue by category and region<br>**Rejected Rows**: rows that couldn't be trusted (missing or invalid date, price or quantity), each with the reason, so nothing is silently thrown away |
| 📕 **`sales_report.pdf`** | A one-page summary with the key KPIs and two charts (monthly revenue trend, top 5 products), ready to send to the business owner |

## Before → after

| | Before | After |
|---|---|---|
| **Format** | Mixed dates, currency as text, inconsistent casing | Standardized types, title-cased text |
| **Duplicates** | Present (re-export artifacts) | Removed automatically, count reported |
| **Invalid rows** | Mixed in with good data | Separated with a reason, nothing hidden |
| **Reporting** | Manual pivot tables, ~30–60 min | Excel + PDF report, < 1 second |

On the included 501-row sample file: **15 duplicates removed, 6 invalid rows flagged, 480 clean rows** processed and reported in about 0.3 s.

> [!TIP]
> The results of that sample run are in [`sample-output/`](sample-output/). Open [`processed_sales.xlsx`](sample-output/processed_sales.xlsx) and [`sales_report.pdf`](sample-output/sales_report.pdf) directly, no need to run anything.

## How it works

```
data/raw_sales.csv  →  automate.py  →  output/processed_sales.xlsx
                                    →  output/sales_report.pdf
```

1. **Cleaning**: normalizes text fields, parses multiple date formats, strips currency symbols from prices and drops exact duplicates.
2. **Validation**: rows without a valid date, price or quantity go to the separate *Rejected Rows* sheet with the reason. They're never silently dropped.
3. **KPIs**: total and net revenue, units sold, average line-item value, revenue by category and region, top 5 products, monthly revenue trend.
   <sub>The sample data has no order ID (each row is one product line), so KPIs are per line item rather than per multi-item order.</sub>
4. **Output**: a formatted `.xlsx` (frozen header, autofilter, auto-sized columns) and a branded PDF summary with charts.

## Run it yourself

```bash
python -m venv .venv
.venv\Scripts\activate        # or: source .venv/bin/activate
pip install -r requirements.txt

python generate_sample_data.py                                  # creates data/raw_sales.csv
python automate.py --input data/raw_sales.csv --output-dir output
```

| Option | Default | What it does |
|---|---|---|
| `--input` | `data/raw_sales.csv` | The raw CSV or Excel export to clean |
| `--output-dir` | `output` | Where the `.xlsx` and `.pdf` are written |

It works with any CSV or Excel export that has equivalent columns.

## Adaptable to your data

This demo uses synthetic sales data. For real use, the script is adapted to your actual file (columns, currency, date formats) and to the KPIs and report layout you need: inventory levels, customer segments, regional breakdowns, low-stock alerts, automatic email delivery, a scheduled run, and so on.

---

<p align="center">
  <sub>Built by <a href="https://github.com/devCidras">Gonçalo Cidras</a> · Python · pandas · openpyxl · matplotlib · fpdf2</sub>
</p>
