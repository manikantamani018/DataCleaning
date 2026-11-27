"""Retail sales data cleaning and dashboard project.
Run: python main.py
Input: data/raw_sales_data.xlsx
Output: output/cleaned_sales_dashboard.xlsx and output/dashboard_preview.png
"""
from pathlib import Path
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.drawing.image import Image as XLImage

BASE = Path(__file__).resolve().parent
INPUT = BASE / "data" / "raw_sales_data.xlsx"
OUTPUT_DIR = BASE / "output"
OUTPUT_DIR.mkdir(exist_ok=True)
OUTPUT_XLSX = OUTPUT_DIR / "cleaned_sales_dashboard.xlsx"
PREVIEW = OUTPUT_DIR / "dashboard_preview.png"


def clean_data(raw: pd.DataFrame):
    df = raw.copy()
    # Convert fields to suitable data types; invalid values become missing.
    df["Order_Date"] = pd.to_datetime(df["Order_Date"], errors="coerce", dayfirst=True)
    for col in ["Quantity", "Unit_Price", "Sales_Amount"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # Standardize text: trim spaces and use consistent title case.
    for col in ["Region", "Product", "Sales_Channel", "Customer"]:
        df[col] = df[col].astype("string").str.strip()
    for col in ["Region", "Product", "Sales_Channel"]:
        df[col] = df[col].str.title()

    # Remove exact duplicate records.
    duplicate_count = int(df.duplicated().sum())
    df = df.drop_duplicates().copy()

    # Fill categorical missing values with the mode.
    categorical_fill = {}
    for col in ["Region", "Product", "Sales_Channel", "Customer"]:
        modes = df[col].mode(dropna=True)
        value = str(modes.iloc[0]) if len(modes) else "Unknown"
        categorical_fill[col] = value
        df[col] = df[col].fillna(value)

    # Fill invalid/missing dates with the median valid date.
    median_date = df["Order_Date"].dropna().median()
    if pd.isna(median_date):
        raise ValueError("No valid Order_Date values are available to impute.")
    df["Order_Date"] = df["Order_Date"].fillna(median_date)

    # Fill missing numeric input fields with their medians.
    numeric_fill = {}
    for col in ["Quantity", "Unit_Price"]:
        median = df[col].median()
        if pd.isna(median):
            raise ValueError(f"Column {col} has no valid values to impute.")
        numeric_fill[col] = float(median)
        df[col] = df[col].fillna(median)

    # Derive sales amount consistently rather than trusting a possibly wrong value.
    df["Quantity"] = df["Quantity"].round().astype(int)
    df["Sales_Amount"] = (df["Quantity"] * df["Unit_Price"]).round(2)
    df["Unit_Price"] = df["Unit_Price"].round(2)
    df["Order_Month"] = df["Order_Date"].dt.strftime("%b-%Y")
    return df, duplicate_count, categorical_fill, numeric_fill, median_date


def build_dashboard(clean, raw, duplicate_count, categorical_fill, numeric_fill, median_date):
    total_revenue = float(clean["Sales_Amount"].sum())
    total_orders = int(clean["Order_ID"].nunique())
    avg_order_value = total_revenue / total_orders if total_orders else 0
    units_sold = int(clean["Quantity"].sum())

    region = clean.groupby("Region", as_index=False).agg(
        Revenue=("Sales_Amount", "sum"), Orders=("Order_ID", "nunique"), Units_Sold=("Quantity", "sum")
    ).sort_values("Revenue", ascending=False)
    product = clean.groupby("Product", as_index=False).agg(
        Revenue=("Sales_Amount", "sum"), Units_Sold=("Quantity", "sum")
    ).sort_values("Revenue", ascending=False)
    channel = clean.groupby("Sales_Channel", as_index=False).agg(
        Revenue=("Sales_Amount", "sum"), Orders=("Order_ID", "nunique")
    )
    monthly = clean.groupby("Order_Month", as_index=False).agg(Revenue=("Sales_Amount", "sum"))
    monthly["_sort"] = pd.to_datetime(monthly["Order_Month"], format="%b-%Y")
    monthly = monthly.sort_values("_sort").drop(columns="_sort")

    quality = pd.DataFrame([
        ["Rows in raw file", len(raw), "Original source rows"],
        ["Exact duplicate rows removed", duplicate_count, "Kept first occurrence"],
        ["Missing Region values", int(raw["Region"].isna().sum()), f"Filled with mode: {categorical_fill['Region']}"],
        ["Missing Quantity values", int(pd.to_numeric(raw["Quantity"], errors="coerce").isna().sum()), f"Filled with median: {numeric_fill['Quantity']:.2f}"],
        ["Missing Unit_Price values", int(pd.to_numeric(raw["Unit_Price"], errors="coerce").isna().sum()), f"Filled with median: {numeric_fill['Unit_Price']:.2f}"],
        ["Missing Customer values", int(raw["Customer"].isna().sum()), f"Filled with mode: {categorical_fill['Customer']}"],
        ["Invalid/missing dates", int(pd.to_datetime(raw["Order_Date"], errors="coerce", dayfirst=True).isna().sum()), f"Filled with median date: {median_date.date()}"],
        ["Sales_Amount corrected", int(pd.to_numeric(raw["Sales_Amount"], errors="coerce").isna().sum()), "Recalculated as Quantity × Unit_Price"],
        ["Remaining missing cells", int(clean.isna().sum().sum()), "Validated after cleaning"],
    ], columns=["Check", "Result", "Cleaning_Action"])

    # Static dashboard preview image.
    fig, axes = plt.subplots(2, 2, figsize=(13, 8))
    fig.suptitle("RETAIL SALES PERFORMANCE DASHBOARD", fontsize=17, fontweight="bold")
    fig.text(.08, .91, f"Revenue\n₹{total_revenue:,.0f}", fontsize=12, fontweight="bold")
    fig.text(.30, .91, f"Orders\n{total_orders:,}", fontsize=12, fontweight="bold")
    fig.text(.49, .91, f"Avg Order Value\n₹{avg_order_value:,.0f}", fontsize=12, fontweight="bold")
    fig.text(.75, .91, f"Units Sold\n{units_sold:,}", fontsize=12, fontweight="bold")
    axes[0, 0].bar(region["Region"], region["Revenue"]); axes[0, 0].set_title("Revenue by Region")
    axes[0, 1].bar(product["Product"], product["Revenue"]); axes[0, 1].set_title("Revenue by Product"); axes[0, 1].tick_params(axis="x", rotation=20)
    axes[1, 0].plot(monthly["Order_Month"], monthly["Revenue"], marker="o"); axes[1, 0].set_title("Monthly Revenue Trend"); axes[1, 0].tick_params(axis="x", rotation=25)
    axes[1, 1].pie(channel["Revenue"], labels=channel["Sales_Channel"], autopct="%1.1f%%"); axes[1, 1].set_title("Revenue Share by Channel")
    fig.tight_layout(rect=[0, 0, 1, .86])
    fig.savefig(PREVIEW, dpi=150, bbox_inches="tight")
    plt.close(fig)

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl", datetime_format="dd-mmm-yyyy") as writer:
        raw.to_excel(writer, sheet_name="Raw_Data", index=False)
        clean.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        quality.to_excel(writer, sheet_name="Data_Quality", index=False)
        region.to_excel(writer, sheet_name="Region_Summary", index=False)
        product.to_excel(writer, sheet_name="Product_Summary", index=False)
        channel.to_excel(writer, sheet_name="Channel_Summary", index=False)
        monthly.to_excel(writer, sheet_name="Monthly_Summary", index=False)

    wb = load_workbook(OUTPUT_XLSX)
    navy, white = "17365D", "FFFFFF"
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"; ws.sheet_view.showGridLines = False
        for cell in ws[1]:
            cell.font = Font(bold=True, color=white)
            cell.fill = PatternFill("solid", fgColor=navy)
            cell.alignment = Alignment(horizontal="center")
        for col_cells in ws.columns:
            width = min(max(max(len(str(c.value or "")) for c in col_cells[:300]) + 2, 12), 36)
            ws.column_dimensions[get_column_letter(col_cells[0].column)].width = width
    for sheet, name in [("Raw_Data", "RawDataTable"), ("Cleaned_Data", "CleanedDataTable")]:
        ws = wb[sheet]
        table = Table(displayName=name, ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)

    dash = wb.create_sheet("Dashboard", 0)
    dash.sheet_view.showGridLines = False
    dash.merge_cells("A1:N1"); dash["A1"] = "RETAIL SALES PERFORMANCE DASHBOARD"
    dash["A1"].font = Font(size=18, bold=True, color=white); dash["A1"].fill = PatternFill("solid", fgColor=navy)
    dash["A1"].alignment = Alignment(horizontal="center")
    kpis = [("A3:C3", "A4:C5", "TOTAL REVENUE", total_revenue, '₹#,##0'),
            ("D3:F3", "D4:F5", "TOTAL ORDERS", total_orders, '#,##0'),
            ("G3:I3", "G4:I5", "AVG ORDER VALUE", avg_order_value, '₹#,##0'),
            ("J3:L3", "J4:L5", "UNITS SOLD", units_sold, '#,##0')]
    for lr, vr, label, value, fmt in kpis:
        dash.merge_cells(lr); dash.merge_cells(vr)
        a, b = dash[lr.split(":")[0]], dash[vr.split(":")[0]]
        a.value = label; a.font = Font(bold=True, color=white); a.fill = PatternFill("solid", fgColor="4472C4"); a.alignment = Alignment(horizontal="center")
        b.value = value; b.number_format = fmt; b.font = Font(bold=True, size=17, color=navy); b.fill = PatternFill("solid", fgColor="D9EAF7"); b.alignment = Alignment(horizontal="center", vertical="center")
    dash["M3"] = "Top Product"; dash["M4"] = product.iloc[0]["Product"]
    dash["M5"] = "Top Region"; dash["M6"] = region.iloc[0]["Region"]

    def summary_block(title, frame, row, col):
        dash.cell(row, col, title).font = Font(bold=True, color=navy)
        for j, name in enumerate(frame.columns, col):
            c = dash.cell(row + 1, j, name); c.font = Font(bold=True, color=white); c.fill = PatternFill("solid", fgColor="5B9BD5")
        for i, values in enumerate(frame.itertuples(index=False), row + 2):
            for j, value in enumerate(values, col): dash.cell(i, j, value)
        return row + 1, row + 1 + len(frame)

    r_region = summary_block("Region Summary", region, 24, 1)
    r_product = summary_block("Product Summary", product, 24, 5)
    r_channel = summary_block("Channel Summary", channel, 24, 9)
    r_month = summary_block("Monthly Summary", monthly, 34, 1)

    def add_chart(chart, source, cats, anchor):
        chart.add_data(Reference(dash, min_col=source[0], max_col=source[0], min_row=source[1], max_row=source[2]), titles_from_data=True)
        chart.set_categories(Reference(dash, min_col=cats[0], min_row=cats[1], max_row=cats[2]))
        chart.height, chart.width = 7, 12
        dash.add_chart(chart, anchor)

    c1 = BarChart(); c1.type = "col"; c1.title = "Revenue by Region"; c1.y_axis.title = "Revenue (₹)"
    add_chart(c1, (2, r_region[0], r_region[1]), (1, r_region[0]+1, r_region[1]), "A8")
    c2 = BarChart(); c2.type = "bar"; c2.title = "Revenue by Product"
    add_chart(c2, (6, r_product[0], r_product[1]), (5, r_product[0]+1, r_product[1]), "H8")
    c3 = PieChart(); c3.title = "Revenue by Channel"
    add_chart(c3, (10, r_channel[0], r_channel[1]), (9, r_channel[0]+1, r_channel[1]), "A19")
    c3.dataLabels = DataLabelList(); c3.dataLabels.showPercent = True
    c4 = LineChart(); c4.title = "Monthly Revenue Trend"; c4.y_axis.title = "Revenue (₹)"
    add_chart(c4, (2, r_month[0], r_month[1]), (1, r_month[0]+1, r_month[1]), "H19")

    notes = ["CLEANING NOTES",
             "1. Exact duplicate records removed; first occurrence retained.",
             f"2. Missing Quantity and Unit_Price values filled with medians: {numeric_fill['Quantity']:.2f} and ₹{numeric_fill['Unit_Price']:.2f}.",
             "3. Missing categorical values filled using the mode; text values trimmed and standardized.",
             f"4. Invalid dates replaced with median valid date: {median_date.date()}.",
             "5. Sales_Amount recalculated as Quantity × Unit_Price.",
             "6. Review imputed values and business rules before using this method on real company data."]
    for idx, note in enumerate(notes, 42):
        dash.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=14)
        dash.cell(idx, 1, note).alignment = Alignment(wrap_text=True)
        if idx == 42:
            dash.cell(idx, 1).font = Font(bold=True, color=white); dash.cell(idx, 1).fill = PatternFill("solid", fgColor=navy)
    for col in range(1, 15): dash.column_dimensions[get_column_letter(col)].width = 13
    dash.column_dimensions["A"].width = 16

    preview = wb.create_sheet("Dashboard_Preview", 1)
    preview["A1"] = "Dashboard Preview"; preview["A1"].font = Font(bold=True, size=16, color=navy)
    image = XLImage(str(PREVIEW)); image.width = 1050; image.height = 650; preview.add_image(image, "A3")
    wb.save(OUTPUT_XLSX)

    print(f"Raw rows: {len(raw)} | Cleaned rows: {len(clean)} | Duplicates removed: {duplicate_count}")
    print(f"Revenue: ₹{total_revenue:,.2f} | Orders: {total_orders} | Units sold: {units_sold}")
    print(f"Saved workbook: {OUTPUT_XLSX}")
    print(f"Saved preview: {PREVIEW}")


def main():
    if not INPUT.exists():
        raise FileNotFoundError(f"Input Excel file not found: {INPUT}")
    raw = pd.read_excel(INPUT, sheet_name="Raw_Data")
    clean, duplicates, cat_fill, num_fill, median_date = clean_data(raw)
    build_dashboard(clean, raw, duplicates, cat_fill, num_fill, median_date)


if __name__ == "__main__":
    main()
