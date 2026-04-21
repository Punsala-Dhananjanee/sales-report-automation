# 📊 Sales Report Automation

An automated Python tool that reads raw sales data (CSV/Excel), calculates revenue, profit, and margins, and exports a beautifully formatted multi-sheet Excel report.

## Features

- ✅ Reads CSV or Excel sales data
- ✅ Auto-calculates Revenue, Profit, Margins
- ✅ Summary KPI dashboard
- ✅ Breakdowns by Region, Salesperson, Product, Month
- ✅ Embedded bar charts
- ✅ Professional Excel formatting with color coding
- ✅ CLI support for custom input/output paths

## Project Structure

```
sales-report-automation/
├── data/
│   └── sales_data.csv          # Sample input data
├── reports/                    # Generated reports saved here
├── src/
│   ├── __init__.py
│   ├── data_loader.py          # Load & validate sales data
│   ├── analytics.py            # KPIs and aggregations
│   └── report_generator.py     # Excel report builder
├── tests/
│   ├── __init__.py
│   └── test_analytics.py       # Unit tests
├── main.py                     # Entry point
├── requirements.txt
├── .gitignore
└── README.md
```

## Quickstart

```bash
# 1. Clone the repo
git clone https://github.com/Punsala-Dhananjanee/sales-report-automation.git
cd sales-report-automation

# 2. Create virtual environment
python -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run with sample data
python main.py

# 5. Custom input/output
python main.py --input data/my_sales.csv --output reports/q1_report.xlsx
```

## Input Format

Your CSV/Excel file must have these columns:

| Column | Type | Description |
|---|---|---|
| Date | date | Transaction date |
| Region | string | Sales region |
| Salesperson | string | Rep name |
| Product | string | Product name |
| Category | string | Product category |
| Units_Sold | int | Quantity sold |
| Unit_Price | float | Selling price per unit |
| Cost_Per_Unit | float | Cost per unit |

## Running Tests

```bash
pytest tests/ -v
```

## Output

The generated Excel report contains 6 sheets:

| Sheet | Contents |
|---|---|
| 📊 Summary | KPI cards + monthly performance table |
| 📋 Raw Data | Filtered, formatted transaction data |
| 🌍 By Region | Revenue/profit breakdown by region |
| 👤 By Salesperson | Individual rep performance |
| 📦 By Product | Product-level analysis |
| 📈 Charts Data | Bar charts (monthly + regional) |

## License

MIT
