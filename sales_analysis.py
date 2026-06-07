"""
================================================================
SALES DATA ANALYSIS  —  CANDIDATE ASSESSMENT TASK
================================================================
OUTPUT  :  Sales_Analysis_Report.xlsx  (7 formatted sheets)

HOW TO RUN
----------
Step 1  — Install libraries (one-time, in your terminal):
            pip install pandas openpyxl

Step 2  — Place this file in the SAME FOLDER as your CSV files
            (sale1.csv, sale2.csv … sale15.csv)

Step 3  — Run:
            python sales_analysis.py

Step 4  — Open Sales_Analysis_Report.xlsx

WHY NOT LOAD RAW DATA INTO EXCEL?
-----------------------------------
15 files × ~100 MB = ~1.5 GB of raw data.
Excel hard-limits at ~1 million rows and will crash or freeze.
Python reads everything in memory, does ALL calculations, then
writes only the small summarised tables into the Excel report.
================================================================
"""

import pandas as pd
import numpy as np
import glob
import os
import warnings
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

warnings.filterwarnings("ignore")

# ── CONFIGURATION ────────────────────────────────────────────
CSV_FOLDER   = "."               # Folder with your CSV files (. = same folder)
FILE_PATTERN = "sale*.csv"       # Matches sale1.csv, sale2.csv … sale15.csv
OUTPUT_FILE  = "Sales_Analysis_Report.xlsx"
# ─────────────────────────────────────────────────────────────


# ================================================================
# 1.  LOAD  —  Read all CSV files and combine into one DataFrame
# ================================================================

def load_all_files(folder, pattern):
    files = sorted(glob.glob(os.path.join(folder, pattern)))

    if not files:
        raise FileNotFoundError(
            f"\n❌  No files found matching '{pattern}' in '{os.path.abspath(folder)}'.\n"
            f"    Make sure your CSV files are in the same folder as this script.\n"
        )

    print(f"\n✅  Found {len(files)} file(s):")
    for f in files:
        mb = os.path.getsize(f) / 1_048_576
        print(f"    • {os.path.basename(f)}  ({mb:.1f} MB)")

    # Use category and float32 dtypes to cut memory roughly in half
    dtype_map = {
        "Brand":         "category",
        "Location":      "category",
        "Channel":       "category",
        "Category":      "category",
        "ArticleType":   "category",
        "Color":         "category",
        "Size":          "category",
        "PaymentMode":   "category",
        "CustomerCity":  "category",
        "RetailPrice":   "float32",
        "DiscountPercent":"float32",
        "SellingPrice":  "float32",
        "Qty":           "float32",
        "GrossSales":    "float32",
        "DiscountAmount":"float32",
        "NetSales":      "float32",
    }

    print()
    dfs = []
    for f in files:
        print(f"    Loading {os.path.basename(f)} ...", end=" ", flush=True)
        tmp = pd.read_csv(
            f,
            dtype=dtype_map,
            parse_dates=["SaleDate"],
            dayfirst=False,
            low_memory=False,
        )
        dfs.append(tmp)
        print(f"{len(tmp):,} rows")

    df = pd.concat(dfs, ignore_index=True)
    print(f"\n    ✅  Combined: {len(df):,} rows  ×  {len(df.columns)} columns")
    return df


# ================================================================
# 2.  PREPARE  —  Clean, validate, add helper columns
# ================================================================

def prepare_data(df):
    print("\n" + "=" * 55)
    print("  STEP 2 — DATA PREPARATION & VALIDATION")
    print("=" * 55)

    # Ensure datetime
    if not pd.api.types.is_datetime64_any_dtype(df["SaleDate"]):
        df["SaleDate"] = pd.to_datetime(df["SaleDate"], dayfirst=False)

    # Time-based helper columns
    df["Week"]      = df["SaleDate"].dt.isocalendar().week.astype(int)
    df["WeekLabel"] = "Week " + df["Week"].astype(str)

    # ── Missing values ──────────────────────────────────────
    print("\n  Missing Values:")
    miss_count = df.isnull().sum()
    miss_pct   = (miss_count / len(df) * 100).round(2)
    missing_df = pd.DataFrame({"Missing Count": miss_count, "Missing %": miss_pct})
    missing_df = missing_df[missing_df["Missing Count"] > 0]

    if missing_df.empty:
        print("    ✅  None found!")
    else:
        print(missing_df.to_string())

    # Fill numeric NaN with 0
    for col in ["RetailPrice","DiscountPercent","SellingPrice",
                "Qty","GrossSales","DiscountAmount","NetSales"]:
        df[col] = df[col].fillna(0)

    # ── Duplicates ──────────────────────────────────────────
    print("\n  Duplicate Rows:")
    dupes = df.duplicated().sum()
    if dupes:
        print(f"    ⚠️   Found {dupes:,} — removing ...")
        df = df.drop_duplicates().reset_index(drop=True)
        print(f"    ✅  Remaining: {len(df):,} rows")
    else:
        print("    ✅  None found!")

    # ── Validation (tolerance ±1 PKR for rounding) ──────────
    print("\n  Calculation Validation (±1 PKR tolerance):")
    tol   = 1
    total = len(df)

    calc_gross   = df["RetailPrice"] * df["Qty"]
    calc_disc    = (df["GrossSales"] * df["DiscountPercent"] / 100).round(0)
    calc_net     = df["GrossSales"] - df["DiscountAmount"]

    gs_ok = int((abs(df["GrossSales"]     - calc_gross)  <= tol).sum())
    da_ok = int((abs(df["DiscountAmount"] - calc_disc)   <= tol).sum())
    ns_ok = int((abs(df["NetSales"]       - calc_net)    <= tol).sum())

    print(f"    GrossSales   = RetailPrice × Qty          : {gs_ok:,}/{total:,}  ({gs_ok/total*100:.1f}%)")
    print(f"    DiscountAmt  = GrossSales × Discount%/100 : {da_ok:,}/{total:,}  ({da_ok/total*100:.1f}%)")
    print(f"    NetSales     = GrossSales − DiscountAmt   : {ns_ok:,}/{total:,}  ({ns_ok/total*100:.1f}%)")

    validation_df = pd.DataFrame({
        "Check": [
            "GrossSales = RetailPrice × Qty",
            "DiscountAmt = GrossSales × Discount% / 100",
            "NetSales = GrossSales − DiscountAmount",
        ],
        "Matching Rows": [gs_ok, da_ok, ns_ok],
        "Total Rows":    [total, total, total],
        "Match %":       [round(gs_ok/total*100, 2), round(da_ok/total*100, 2), round(ns_ok/total*100, 2)],
    })

    return df, missing_df, validation_df


# ================================================================
# 3.  KPI ENGINE
# ================================================================

def calc_overall_kpis(df):
    """Return overall KPIs as an ordered dict."""
    net    = float(df["NetSales"].sum())
    gross  = float(df["GrossSales"].sum())
    disc   = float(df["DiscountAmount"].sum())
    qty    = float(df["Qty"].sum())
    orders = int(df["InvoiceNo"].nunique())
    asp    = round(net / qty, 2)    if qty    > 0 else 0
    atv    = round(net / orders, 2) if orders > 0 else 0
    disc_pct = round(disc / gross * 100, 2) if gross > 0 else 0

    return {
        "Net Sales":       round(net, 0),
        "Gross Sales":     round(gross, 0),
        "Discount Amount": round(disc, 0),
        "Discount %":      disc_pct,
        "Qty Sold":        int(qty),
        "Total Orders":    orders,
        "ASP (Avg Selling Price)": asp,
        "ATV (Avg Transaction Value)": atv,
    }


def group_kpis(df, group_col):
    """
    Fast grouped KPI calculation using pandas aggregation.
    Returns a DataFrame with: group_col, Gross Sales, Discount Amount,
    Net Sales, Discount %, Qty Sold, Total Orders, ASP, ATV, Contribution %
    """
    grp = (
        df.groupby(group_col, observed=True)
        .agg(
            GrossSales    =("GrossSales",    "sum"),
            DiscountAmount=("DiscountAmount", "sum"),
            NetSales      =("NetSales",       "sum"),
            Qty           =("Qty",            "sum"),
            Orders        =("InvoiceNo",      "nunique"),
        )
        .reset_index()
    )

    grp.rename(columns={
        "GrossSales":     "Gross Sales",
        "DiscountAmount": "Discount Amount",
        "NetSales":       "Net Sales",
        "Qty":            "Qty Sold",
        "Orders":         "Total Orders",
    }, inplace=True)

    total_net = grp["Net Sales"].sum()

    grp["Discount %"]    = (grp["Discount Amount"] / grp["Gross Sales"] * 100).round(2).fillna(0)
    grp["ASP"]           = (grp["Net Sales"] / grp["Qty Sold"]).round(2).fillna(0)
    grp["ATV"]           = (grp["Net Sales"] / grp["Total Orders"]).round(2).fillna(0)
    grp["Contribution %"]= (grp["Net Sales"] / total_net * 100).round(2)

    for col in ["Gross Sales", "Discount Amount", "Net Sales"]:
        grp[col] = grp[col].round(0)

    grp["Qty Sold"]     = grp["Qty Sold"].round(0).astype(int)
    grp["Total Orders"] = grp["Total Orders"].astype(int)

    return grp


# ================================================================
# 4.  ANALYSIS MODULES
# ================================================================

def sales_summary(df):
    """Day-wise and week-wise summaries."""
    day = group_kpis(df, "SaleDate").copy()
    day["SaleDate"] = pd.to_datetime(day["SaleDate"]).dt.strftime("%d-%b-%Y")
    day = day.sort_values("SaleDate").reset_index(drop=True)

    week = group_kpis(df, "WeekLabel").sort_values("WeekLabel").reset_index(drop=True)
    return day, week


def product_analysis(df):
    """Top-10 and worst-10 products by sales and quantity."""
    prod = group_kpis(df, "ProductName")
    return (
        prod.nlargest (10, "Net Sales").reset_index(drop=True),
        prod.nsmallest(10, "Net Sales").reset_index(drop=True),
        prod.nlargest (10, "Qty Sold").reset_index(drop=True),
        prod.nsmallest(10, "Qty Sold").reset_index(drop=True),
    )


def location_analysis(df):
    """Top-10, worst-10 locations; retail vs e-commerce split."""
    loc     = group_kpis(df, "Location")
    channel = group_kpis(df, "Channel")
    return (
        loc.nlargest (10, "Net Sales").reset_index(drop=True),
        loc.nsmallest(10, "Net Sales").reset_index(drop=True),
        channel.sort_values("Net Sales", ascending=False).reset_index(drop=True),
    )


def price_range_analysis(df):
    """Bucket by retail price and summarise."""
    bins   = [0, 999, 1_999, 2_999, 4_999, float("inf")]
    labels = ["Below 1,000", "1,000–1,999", "2,000–2,999", "3,000–4,999", "5,000+"]

    tmp = df.copy()
    tmp["PriceRange"] = pd.cut(tmp["RetailPrice"], bins=bins, labels=labels, right=True)

    price = group_kpis(tmp, "PriceRange")
    price["PriceRange"] = price["PriceRange"].astype(str)
    return price


def asp_atv_breakdown(df):
    """ASP & ATV by day, location, and category."""
    cols = ["Net Sales", "Qty Sold", "Total Orders", "ASP", "ATV"]

    by_day = group_kpis(df, "SaleDate").copy()
    by_day["SaleDate"] = pd.to_datetime(by_day["SaleDate"]).dt.strftime("%d-%b-%Y")
    by_day = by_day.sort_values("SaleDate")[["SaleDate"] + cols].reset_index(drop=True)

    by_loc = group_kpis(df, "Location")
    by_loc = by_loc.sort_values("Net Sales", ascending=False)[["Location"] + cols].reset_index(drop=True)

    by_cat = group_kpis(df, "Category")
    by_cat = by_cat.sort_values("Net Sales", ascending=False)[["Category"] + cols].reset_index(drop=True)

    return by_day, by_loc, by_cat


# ================================================================
# 5.  EXCEL HELPERS
# ================================================================

DARK_BLUE  = "1F3864"
MED_BLUE   = "2E75B6"
LIGHT_BLUE = "DDEEFF"
ALT_ROW    = "EEF4FB"
RED_TITLE  = "C00000"
WHITE      = "FFFFFF"

_hdr_fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
_hdr_font = Font(bold=True, color=WHITE, size=9, name="Arial")
_hdr_align= Alignment(horizontal="center", vertical="center", wrap_text=True)
_alt_fill = PatternFill(start_color=ALT_ROW,  end_color=ALT_ROW,  fill_type="solid")
_thin     = Side(style="thin", color="BBBBBB")
_border   = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _style_header_row(ws, row_num, n_cols):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row_num, column=c)
        cell.fill      = _hdr_fill
        cell.font      = _hdr_font
        cell.alignment = _hdr_align
        cell.border    = _border


def _style_data_rows(ws, first_row, last_row, n_cols):
    for r in range(first_row, last_row + 1):
        use_alt = (r - first_row) % 2 == 1
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font      = Font(size=9, name="Arial")
            cell.alignment = Alignment(vertical="center")
            cell.border    = _border
            if use_alt:
                cell.fill = _alt_fill
            # Right-align numbers
            if isinstance(cell.value, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if c > 1:  # keep first col left-aligned (labels)
                    cell.number_format = "#,##0.00" if isinstance(cell.value, float) else "#,##0"


def auto_width(ws, max_w=50):
    for col in ws.columns:
        vals = [str(c.value) if c.value is not None else "" for c in col]
        best = max((len(v) for v in vals), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(best + 3, max_w)


def write_section(ws, title, df, start_row, title_color=DARK_BLUE):
    """
    Write a titled section (heading + DataFrame) starting at start_row.
    Returns the next free row number after the section.
    """
    # Section title
    title_cell = ws.cell(row=start_row, column=1, value=title)
    title_cell.font = Font(bold=True, size=11, color=title_color, name="Arial")
    ws.row_dimensions[start_row].height = 18

    header_row = start_row + 1
    n_cols     = len(df.columns)

    # Write header + data via dataframe_to_rows
    for i, row_data in enumerate(dataframe_to_rows(df, index=False, header=True)):
        for j, val in enumerate(row_data, start=1):
            ws.cell(row=header_row + i - 1, column=j, value=val)

    last_data_row = header_row + len(df)          # inclusive

    _style_header_row(ws, header_row, n_cols)
    _style_data_rows(ws, header_row + 1, last_data_row, n_cols)

    return last_data_row + 3                      # gap before next section


# ================================================================
# 6.  EXCEL EXPORT
# ================================================================

def export_to_excel(data, output_path):
    wb = Workbook()
    wb.remove(wb.active)

    overall_kpis  = data["overall_kpis"]
    missing_df    = data["missing_df"]
    validation_df = data["validation_df"]

    # ── Sheet 1: Overview ────────────────────────────────────
    ws1 = wb.create_sheet("Overview")

    ws1.merge_cells("A1:I1")
    ws1["A1"] = "SALES ANALYSIS REPORT  —  15 DAYS SUMMARY"
    ws1["A1"].font      = Font(bold=True, size=15, color=DARK_BLUE, name="Arial")
    ws1["A1"].alignment = Alignment(horizontal="center")
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:I2")
    ws1["A2"] = f"Generated: {datetime.now().strftime('%d %B %Y  %I:%M %p')}"
    ws1["A2"].font      = Font(italic=True, size=9, color="808080", name="Arial")
    ws1["A2"].alignment = Alignment(horizontal="center")

    # KPI table
    kpi_header_row = 4
    ws1.cell(row=kpi_header_row, column=1, value="KPI").fill = _hdr_fill
    ws1.cell(row=kpi_header_row, column=2, value="Value").fill = _hdr_fill
    for c in [1, 2]:
        cell = ws1.cell(row=kpi_header_row, column=c)
        cell.font = _hdr_font; cell.alignment = _hdr_align; cell.border = _border

    kpi_colors = [
        "E2EFDA","DEEBF7","FCE4D6","FFF2CC",
        "E2EFDA","DEEBF7","FFF2CC","FCE4D6",
    ]
    for i, (k, v) in enumerate(overall_kpis.items()):
        r = kpi_header_row + 1 + i
        bg = PatternFill(start_color=kpi_colors[i % len(kpi_colors)],
                         end_color=kpi_colors[i % len(kpi_colors)], fill_type="solid")
        kc = ws1.cell(row=r, column=1, value=k)
        vc = ws1.cell(row=r, column=2, value=v)
        for c in [kc, vc]:
            c.fill = bg; c.border = _border
            c.font = Font(size=10, name="Arial")
        kc.font = Font(bold=True, size=10, name="Arial")
        kc.alignment = Alignment(horizontal="left", vertical="center")
        vc.alignment = Alignment(horizontal="right", vertical="center")
        vc.number_format = "#,##0.00" if isinstance(v, float) else "#,##0"

    next_r = kpi_header_row + 1 + len(overall_kpis) + 2

    # Missing values
    if missing_df.empty:
        ws1.cell(row=next_r, column=1,
                 value="✅  No missing values detected in the dataset.").font = Font(
                     color="375623", bold=True, name="Arial")
        next_r += 3
    else:
        next_r = write_section(ws1, "⚠️  Missing Values", missing_df.reset_index(), next_r, RED_TITLE)

    # Validation
    next_r = write_section(ws1, "✅  Data Validation Summary", validation_df, next_r)

    ws1.column_dimensions["A"].width = 42
    ws1.column_dimensions["B"].width = 22

    # ── Sheet 2: Day-wise ────────────────────────────────────
    ws2 = wb.create_sheet("Day-wise Sales")
    write_section(ws2, "📅  Day-wise Sales Summary", data["day_summary"], 1)
    auto_width(ws2)

    # ── Sheet 3: Week-wise ───────────────────────────────────
    ws3 = wb.create_sheet("Week-wise Sales")
    write_section(ws3, "📆  Week-wise Sales Summary", data["week_summary"], 1)
    auto_width(ws3)

    # ── Sheet 4: Product Analysis ────────────────────────────
    ws4 = wb.create_sheet("Product Analysis")
    r = write_section(ws4, "🏆  Top 10 Products by Net Sales",     data["top10_sales"],   1)
    r = write_section(ws4, "⬇️   Worst 10 Products by Net Sales",  data["worst10_sales"], r, RED_TITLE)
    r = write_section(ws4, "🏆  Top 10 Products by Qty Sold",      data["top10_qty"],     r)
    r = write_section(ws4, "⬇️   Worst 10 Products by Qty Sold",   data["worst10_qty"],   r, RED_TITLE)
    auto_width(ws4)

    # ── Sheet 5: Location Analysis ───────────────────────────
    ws5 = wb.create_sheet("Location Analysis")
    r = write_section(ws5, "🏆  Top 10 Locations by Net Sales",    data["top10_loc"],     1)
    r = write_section(ws5, "⬇️   Worst 10 Locations by Net Sales", data["worst10_loc"],   r, RED_TITLE)
    r = write_section(ws5, "🔀  Channel Split (Retail vs E-Commerce)", data["channel"],   r)
    auto_width(ws5)

    # ── Sheet 6: Price Range ─────────────────────────────────
    ws6 = wb.create_sheet("Price Range")
    write_section(ws6, "💰  Sales by Price Range Bucket", data["price_range"], 1)
    auto_width(ws6)

    # ── Sheet 7: ASP & ATV ───────────────────────────────────
    ws7 = wb.create_sheet("ASP and ATV")
    r = write_section(ws7, "📈  ASP & ATV by Day",      data["asp_day"], 1)
    r = write_section(ws7, "📍  ASP & ATV by Location", data["asp_loc"], r)
    r = write_section(ws7, "🏷️   ASP & ATV by Category", data["asp_cat"], r)
    auto_width(ws7)

    wb.save(output_path)
    print(f"\n  ✅  Report saved  →  {output_path}")


# ================================================================
# 7.  MAIN
# ================================================================

def main():
    print("=" * 55)
    print("  SALES DATA ANALYSIS  —  CANDIDATE ASSESSMENT TASK")
    print("=" * 55)
    print(f"  Started : {datetime.now().strftime('%d %B %Y  %I:%M %p')}")

    # Load
    df = load_all_files(CSV_FOLDER, FILE_PATTERN)

    # Prepare
    df, missing_df, validation_df = prepare_data(df)

    # Overall KPIs
    print("\n  Overall KPIs:")
    overall_kpis = calc_overall_kpis(df)
    for k, v in overall_kpis.items():
        print(f"    {k:<35s}: {v:>15}")

    # Analysis
    print("\n  Running analysis modules ...")
    day_summary,  week_summary                  = sales_summary(df)
    top10_sales,  worst10_sales, top10_qty, worst10_qty = product_analysis(df)
    top10_loc,    worst10_loc,   channel                = location_analysis(df)
    price_range                                 = price_range_analysis(df)
    asp_day,      asp_loc,       asp_cat         = asp_atv_breakdown(df)
    print("  ✅  All modules done!")

    # Export
    print("\n  Exporting to Excel ...")
    export_to_excel(
        {
            "overall_kpis":  overall_kpis,
            "missing_df":    missing_df,
            "validation_df": validation_df,
            "day_summary":   day_summary,
            "week_summary":  week_summary,
            "top10_sales":   top10_sales,
            "worst10_sales": worst10_sales,
            "top10_qty":     top10_qty,
            "worst10_qty":   worst10_qty,
            "top10_loc":     top10_loc,
            "worst10_loc":   worst10_loc,
            "channel":       channel,
            "price_range":   price_range,
            "asp_day":       asp_day,
            "asp_loc":       asp_loc,
            "asp_cat":       asp_cat,
        },
        OUTPUT_FILE,
    )

    print(f"\n🎉  Done!  Open '{OUTPUT_FILE}' to view your report.")
    print("=" * 55)


if __name__ == "__main__":
    main()
