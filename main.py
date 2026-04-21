"""
Sales Report Automation
-----------------------
Entry point: python main.py [--input <path>] [--output <path>]
"""

import argparse
from datetime import datetime
from pathlib import Path

from src.analytics import by_month, by_product, by_region, by_salesperson, summary_kpis
from src.data_loader import load_sales_data
from src.report_generator import generate_report


def parse_args():
    parser = argparse.ArgumentParser(description="Automated Sales Report Generator")
    parser.add_argument(
        "--input", "-i",
        default="data/sales_data.csv",
        help="Path to sales data (CSV or XLSX). Default: data/sales_data.csv"
    )
    parser.add_argument(
        "--output", "-o",
        default=None,
        help="Output path for the report XLSX. Default: reports/sales_report_<timestamp>.xlsx"
    )
    return parser.parse_args()


def main():
    args = parse_args()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = args.output or f"reports/sales_report_{timestamp}.xlsx"

    print("=" * 55)
    print("   📊  SALES REPORT AUTOMATION")
    print("=" * 55)

    print(f"\n[1/4] Loading data from  →  {args.input}")
    df = load_sales_data(args.input)
    print(f"      ✅  {len(df)} transactions loaded")

    print("\n[2/4] Running analytics …")
    kpis      = summary_kpis(df)
    region    = by_region(df)
    salesperson = by_salesperson(df)
    product   = by_product(df)
    monthly   = by_month(df)
    print("      ✅  KPIs, regional, product & monthly summaries ready")

    print("\n[3/4] Generating Excel report …")
    generate_report(
        df=df,
        kpis=kpis,
        region_df=region,
        salesperson_df=salesperson,
        product_df=product,
        monthly_df=monthly,
        output_path=output_path,
    )

    print(f"\n[4/4] Report saved  →  {output_path}")
    print("\n" + "=" * 55)
    print("   KEY METRICS")
    print("=" * 55)
    print(f"   💰  Total Revenue   : ${kpis['Total Revenue']:>12,.2f}")
    print(f"   📦  Total Cost      : ${kpis['Total Cost']:>12,.2f}")
    print(f"   📈  Total Profit    : ${kpis['Total Profit']:>12,.2f}")
    print(f"   🎯  Profit Margin   : {kpis['Overall Margin %']:>11.1f}%")
    print(f"   🛒  Units Sold      : {int(kpis['Total Units Sold']):>13,}")
    print(f"   🧾  Transactions    : {int(kpis['Total Transactions']):>13,}")
    print("=" * 55)
    print("\n✅  Done! Open the report in Excel / LibreOffice.\n")


if __name__ == "__main__":
    main()
