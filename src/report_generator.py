from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import (
    Alignment, Border, Font, GradientFill, PatternFill, Side
)
from openpyxl.utils import get_column_letter


# ── Palette ──────────────────────────────────────────────────────────────────
DARK_BLUE   = "1F3864"
MID_BLUE    = "2E75B6"
LIGHT_BLUE  = "BDD7EE"
ACCENT_TEAL = "00B0F0"
PROFIT_GRN  = "70AD47"
COST_RED    = "FF0000"
WHITE       = "FFFFFF"
LIGHT_GRAY  = "F2F2F2"
ALT_ROW     = "DEEAF1"

# ── Helpers ───────────────────────────────────────────────────────────────────

def _thin_border(sides="all"):
    thin = Side(style="thin", color="BFBFBF")
    none = Side(style=None)
    if sides == "all":
        return Border(left=thin, right=thin, top=thin, bottom=thin)
    if sides == "bottom":
        return Border(bottom=thin)
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def _header_font(size=11, bold=True, color=WHITE):
    return Font(name="Arial", size=size, bold=bold, color=color)


def _cell_font(size=10, bold=False, color="000000"):
    return Font(name="Arial", size=size, bold=bold, color=color)


def _fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)


def _center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)


def _right():
    return Alignment(horizontal="right", vertical="center")


def _set_col_widths(ws, widths: dict):
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w


def _freeze(ws, cell="A2"):
    ws.freeze_panes = ws[cell]


def _write_header_row(ws, row, headers, fill_color=MID_BLUE):
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font      = _header_font()
        cell.fill      = _fill(fill_color)
        cell.alignment = _center()
        cell.border    = _thin_border()


def _write_data_rows(ws, start_row, data_rows, currency_cols=(), pct_cols=(), int_cols=()):
    for r_idx, row_data in enumerate(data_rows):
        bg = ALT_ROW if r_idx % 2 == 0 else LIGHT_GRAY
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=start_row + r_idx, column=c_idx, value=val)
            cell.font   = _cell_font()
            cell.fill   = _fill(bg)
            cell.border = _thin_border()
            col = c_idx
            if col in currency_cols and isinstance(val, (int, float)):
                cell.number_format = '$#,##0.00'
                cell.alignment = _right()
            elif col in pct_cols and isinstance(val, (int, float)):
                cell.number_format = '0.00"%"'
                cell.alignment = _right()
            elif col in int_cols and isinstance(val, (int, float)):
                cell.number_format = '#,##0'
                cell.alignment = _right()
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")


# ── Sheet builders ────────────────────────────────────────────────────────────

def _build_summary_sheet(wb: Workbook, kpis: dict, df: pd.DataFrame):
    ws = wb.active
    ws.title = "📊 Summary"
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 50

    # Title banner
    ws.merge_cells("A1:F1")
    title = ws["A1"]
    title.value    = f"SALES PERFORMANCE REPORT  |  Generated {datetime.now().strftime('%B %d, %Y')}"
    title.font     = Font(name="Arial", size=16, bold=True, color=WHITE)
    title.fill     = _fill(DARK_BLUE)
    title.alignment = _center()

    # KPI Cards  (row 3-4)
    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 35
    ws.row_dimensions[5].height = 20

    kpi_pairs = [
        ("Total Revenue",   f"${kpis['Total Revenue']:,.2f}",  MID_BLUE),
        ("Total Profit",    f"${kpis['Total Profit']:,.2f}",   PROFIT_GRN),
        ("Profit Margin",   f"{kpis['Overall Margin %']:.1f}%", ACCENT_TEAL),
        ("Units Sold",      f"{int(kpis['Total Units Sold']):,}", DARK_BLUE),
        ("Transactions",    f"{int(kpis['Total Transactions']):,}", MID_BLUE),
        ("Avg Order Value", f"${kpis['Avg Order Value']:,.2f}", PROFIT_GRN),
    ]
    col_map = ["A", "B", "C", "D", "E", "F"]
    for idx, (label, value, color) in enumerate(kpi_pairs):
        col = col_map[idx]
        lbl_cell = ws[f"{col}3"]
        lbl_cell.value = label
        lbl_cell.font  = Font(name="Arial", size=9, bold=True, color=WHITE)
        lbl_cell.fill  = _fill(color)
        lbl_cell.alignment = _center()

        val_cell = ws[f"{col}4"]
        val_cell.value = value
        val_cell.font  = Font(name="Arial", size=14, bold=True, color=WHITE)
        val_cell.fill  = _fill(color)
        val_cell.alignment = _center()

        btm_cell = ws[f"{col}5"]
        btm_cell.fill = _fill(color)

    # Section: Monthly trend table (row 7+)
    ws["A7"].value = "MONTHLY PERFORMANCE"
    ws["A7"].font  = Font(name="Arial", size=11, bold=True, color=DARK_BLUE)

    from src.analytics import by_month
    monthly = by_month(df)

    headers = ["Month", "Revenue ($)", "Cost ($)", "Profit ($)", "Margin %", "Units Sold", "Transactions"]
    _write_header_row(ws, 8, headers)

    rows = []
    for _, r in monthly.iterrows():
        rows.append([
            r["Month"], r["Revenue"], r["Total_Cost"],
            r["Profit"], r["Profit_Margin_%"],
            int(r["Units_Sold"]), int(r["Transactions"])
        ])
    _write_data_rows(ws, 9, rows, currency_cols={2, 3, 4}, pct_cols={5}, int_cols={6, 7})

    # Totals row
    total_row = len(rows) + 9
    totals = [
        "TOTAL",
        monthly["Revenue"].sum(),
        monthly["Total_Cost"].sum(),
        monthly["Profit"].sum(),
        (monthly["Profit"].sum() / monthly["Revenue"].sum()) * 100,
        int(monthly["Units_Sold"].sum()),
        int(monthly["Transactions"].sum()),
    ]
    for c_idx, val in enumerate(totals, start=1):
        cell = ws.cell(row=total_row, column=c_idx, value=val)
        cell.font   = Font(name="Arial", size=10, bold=True, color=WHITE)
        cell.fill   = _fill(DARK_BLUE)
        cell.border = _thin_border()
        if c_idx in {2, 3, 4}:
            cell.number_format = '$#,##0.00'
            cell.alignment = _right()
        elif c_idx == 5:
            cell.number_format = '0.00"%"'
            cell.alignment = _right()
        elif c_idx in {6, 7}:
            cell.number_format = '#,##0'
            cell.alignment = _right()
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")

    _set_col_widths(ws, {"A": 16, "B": 16, "C": 16, "D": 16, "E": 12, "F": 14, "G": 16})
    _freeze(ws, "A9")


def _build_raw_data_sheet(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("📋 Raw Data")
    ws.sheet_view.showGridLines = False

    display_cols = ["Date", "Region", "Salesperson", "Product", "Category",
                    "Units_Sold", "Unit_Price", "Cost_Per_Unit",
                    "Revenue", "Total_Cost", "Profit", "Profit_Margin_%"]
    data = df[display_cols].copy()
    data["Date"] = data["Date"].dt.strftime("%Y-%m-%d")

    headers = ["Date", "Region", "Salesperson", "Product", "Category",
               "Units", "Unit Price", "Unit Cost",
               "Revenue", "Total Cost", "Profit", "Margin %"]
    _write_header_row(ws, 1, headers)

    rows = [list(r) for _, r in data.iterrows()]
    _write_data_rows(ws, 2, rows,
                     currency_cols={7, 8, 9, 10, 11},
                     pct_cols={12},
                     int_cols={6})

    ws.auto_filter.ref = f"A1:L{len(rows)+1}"
    _set_col_widths(ws, {
        "A": 14, "B": 10, "C": 16, "D": 18, "E": 14,
        "F": 8,  "G": 12, "H": 12, "I": 14, "J": 14, "K": 14, "L": 10
    })
    _freeze(ws, "A2")


def _build_region_sheet(wb: Workbook, region_df: pd.DataFrame):
    ws = wb.create_sheet("🌍 By Region")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:G1")
    title = ws["A1"]
    title.value = "SALES BREAKDOWN BY REGION"
    title.font  = Font(name="Arial", size=13, bold=True, color=WHITE)
    title.fill  = _fill(DARK_BLUE)
    title.alignment = _center()
    ws.row_dimensions[1].height = 30

    headers = ["Region", "Revenue ($)", "Total Cost ($)", "Profit ($)",
               "Margin %", "Units Sold", "Transactions"]
    _write_header_row(ws, 2, headers)

    rows = [[r["Region"], r["Revenue"], r["Total_Cost"], r["Profit"],
             r["Profit_Margin_%"], int(r["Units_Sold"]), int(r["Transactions"])]
            for _, r in region_df.iterrows()]
    _write_data_rows(ws, 3, rows, currency_cols={2, 3, 4}, pct_cols={5}, int_cols={6, 7})

    _set_col_widths(ws, {"A": 14, "B": 16, "C": 16, "D": 16, "E": 12, "F": 14, "G": 16})


def _build_salesperson_sheet(wb: Workbook, sp_df: pd.DataFrame):
    ws = wb.create_sheet("👤 By Salesperson")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:G1")
    title = ws["A1"]
    title.value = "SALES PERFORMANCE BY SALESPERSON"
    title.font  = Font(name="Arial", size=13, bold=True, color=WHITE)
    title.fill  = _fill(DARK_BLUE)
    title.alignment = _center()
    ws.row_dimensions[1].height = 30

    headers = ["Salesperson", "Revenue ($)", "Total Cost ($)", "Profit ($)",
               "Margin %", "Units Sold", "Transactions"]
    _write_header_row(ws, 2, headers)

    rows = [[r["Salesperson"], r["Revenue"], r["Total_Cost"], r["Profit"],
             r["Profit_Margin_%"], int(r["Units_Sold"]), int(r["Transactions"])]
            for _, r in sp_df.iterrows()]
    _write_data_rows(ws, 3, rows, currency_cols={2, 3, 4}, pct_cols={5}, int_cols={6, 7})

    _set_col_widths(ws, {"A": 18, "B": 16, "C": 16, "D": 16, "E": 12, "F": 14, "G": 16})


def _build_product_sheet(wb: Workbook, prod_df: pd.DataFrame):
    ws = wb.create_sheet("📦 By Product")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:G1")
    title = ws["A1"]
    title.value = "PRODUCT PERFORMANCE ANALYSIS"
    title.font  = Font(name="Arial", size=13, bold=True, color=WHITE)
    title.fill  = _fill(DARK_BLUE)
    title.alignment = _center()
    ws.row_dimensions[1].height = 30

    headers = ["Product", "Category", "Revenue ($)", "Total Cost ($)",
               "Profit ($)", "Margin %", "Units Sold"]
    _write_header_row(ws, 2, headers)

    rows = [[r["Product"], r["Category"], r["Revenue"], r["Total_Cost"],
             r["Profit"], r["Profit_Margin_%"], int(r["Units_Sold"])]
            for _, r in prod_df.iterrows()]
    _write_data_rows(ws, 3, rows, currency_cols={3, 4, 5}, pct_cols={6}, int_cols={7})

    _set_col_widths(ws, {"A": 18, "B": 14, "C": 16, "D": 16, "E": 16, "F": 12, "G": 14})


def _build_charts_sheet(wb: Workbook, df: pd.DataFrame,
                         monthly_df: pd.DataFrame, region_df: pd.DataFrame):
    ws = wb.create_sheet("📈 Charts Data")
    ws.sheet_view.showGridLines = False

    # Monthly Revenue & Profit table for chart source
    headers = ["Month", "Revenue", "Profit"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = _header_font()
        cell.fill = _fill(MID_BLUE)
        cell.alignment = _center()

    for r_idx, (_, row) in enumerate(monthly_df.iterrows(), start=2):
        ws.cell(row=r_idx, column=1, value=row["Month"])
        ws.cell(row=r_idx, column=2, value=round(row["Revenue"], 2))
        ws.cell(row=r_idx, column=3, value=round(row["Profit"], 2))

    n_months = len(monthly_df)
    chart1 = BarChart()
    chart1.type   = "col"
    chart1.title  = "Monthly Revenue vs Profit"
    chart1.y_axis.title = "Amount ($)"
    chart1.x_axis.title = "Month"
    chart1.style  = 10
    chart1.width  = 18
    chart1.height = 12

    data_ref    = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=n_months + 1)
    cats_ref    = Reference(ws, min_col=1, min_row=2, max_row=n_months + 1)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.series[0].graphicalProperties.solidFill  = MID_BLUE
    chart1.series[1].graphicalProperties.solidFill  = PROFIT_GRN
    ws.add_chart(chart1, "E1")

    # Region revenue bar chart
    start_row = n_months + 3
    ws.cell(row=start_row, column=1, value="Region")
    ws.cell(row=start_row, column=2, value="Revenue")
    for c in [1, 2]:
        cell = ws.cell(row=start_row, column=c)
        cell.font = _header_font()
        cell.fill = _fill(MID_BLUE)
        cell.alignment = _center()

    for r_idx, (_, row) in enumerate(region_df.iterrows(), start=start_row + 1):
        ws.cell(row=r_idx, column=1, value=row["Region"])
        ws.cell(row=r_idx, column=2, value=round(row["Revenue"], 2))

    n_regions = len(region_df)
    chart2 = BarChart()
    chart2.type   = "bar"
    chart2.title  = "Revenue by Region"
    chart2.y_axis.title = "Region"
    chart2.x_axis.title = "Revenue ($)"
    chart2.style  = 10
    chart2.width  = 18
    chart2.height = 10

    data_ref2 = Reference(ws, min_col=2, min_row=start_row, max_row=start_row + n_regions)
    cats_ref2 = Reference(ws, min_col=1, min_row=start_row + 1, max_row=start_row + n_regions)
    chart2.add_data(data_ref2, titles_from_data=True)
    chart2.set_categories(cats_ref2)
    chart2.series[0].graphicalProperties.solidFill = ACCENT_TEAL
    ws.add_chart(chart2, "E18")

    _set_col_widths(ws, {"A": 14, "B": 16})


# ── Public API ────────────────────────────────────────────────────────────────

def generate_report(
    df: pd.DataFrame,
    kpis: dict,
    region_df: pd.DataFrame,
    salesperson_df: pd.DataFrame,
    product_df: pd.DataFrame,
    monthly_df: pd.DataFrame,
    output_path: str,
):
    wb = Workbook()

    _build_summary_sheet(wb, kpis, df)
    _build_raw_data_sheet(wb, df)
    _build_region_sheet(wb, region_df)
    _build_salesperson_sheet(wb, salesperson_df)
    _build_product_sheet(wb, product_df)
    _build_charts_sheet(wb, df, monthly_df, region_df)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
