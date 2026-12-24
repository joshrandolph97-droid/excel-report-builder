# Excel Report Builder

A Python tool that turns a messy sales CSV or Excel export into a clean, multi-sheet Excel report a business owner can actually use.

Built as a portfolio sample for freelance spreadsheet automation and Python data work. The included sample data is synthetic.

## Why this exists

Small businesses often export sales data with inconsistent dates, missing customers, missing prices, and no revenue totals. This tool cleans the export and builds summary sheets automatically, instead of someone rebuilding pivot tables by hand every week.

## What it creates

- **Summary** — rows processed, total revenue, total units, average order value, missing customers, missing prices
- **By Product** — orders, units, and revenue by product
- **By Category** — revenue by category
- **By Region** — revenue by region
- **By Customer** — revenue by customer
- **Cleaned Data** — normalized dates, numbers, and calculated revenue
- **Issues** — rows with missing values that need human review

## Example

Input sample includes mixed dates and missing values:

```csv
Order Date,Product,Category,Quantity,Unit Price,Customer,Region
2026-11-01,Wireless Mouse,Electronics,3,24.99,Acme LLC,South
11/01/2026,USB-C Cable,Electronics,10,9.50,Acme LLC,South
2026-11-03,USB-C Cable,Electronics,5,N/A,Harbor Co,West
```

Output workbook:

```text
output/sales_report.xlsx
```

## Usage

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

python report_builder.py sample_data/messy_sales.csv --out output/sales_report.xlsx
```

## Tests

```bash
python -m unittest discover -s tests -v
```

## Stack

- Python 3
- pandas
- openpyxl
- unittest

## Possible client adaptations

- Weekly or monthly automated reports
- Inventory, invoice, or appointment exports
- Custom KPIs for a specific business
- Charts and formatted executive summaries
- Email delivery of finished reports

## License

MIT
