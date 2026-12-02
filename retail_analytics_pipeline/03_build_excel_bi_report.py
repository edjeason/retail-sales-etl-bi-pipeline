"""
Step 4: Automated Executive Excel BI Report Generator
-----------------------------------------------------
Executes the analytical SQL queries in 02_kpi_queries.sql against
data/retail_analytics.db and builds a polished, Operate-mode 4-tab Excel BI
report with live formulas, semantic conditional formatting, and native charts.

Author: Edjeason Prado Bilan
"""

import os
import re
import sqlite3
import xlsxwriter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "retail_analytics.db")
SQL_PATH = os.path.join(BASE_DIR, "02_kpi_queries.sql")
OUT_DIR = os.path.join(BASE_DIR, "output")
OUT_FILE = os.path.join(OUT_DIR, "Retail_Sales_BI_Report.xlsx")


def load_sql_queries(path: str) -> dict[str, str]:
    text = open(path, "r", encoding="utf-8").read()
    parts = re.split(r"-- \[QUERY:\s*(\w+)\]", text)[1:]
    return {parts[i]: parts[i + 1].strip() for i in range(0, len(parts), 2)}


def fetch_query(conn: sqlite3.Connection, sql: str):
    cur = conn.execute(sql)
    cols = [d[0] for d in cur.description]
    return cols, cur.fetchall()


def build_report() -> None:
    os.makedirs(OUT_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    queries = load_sql_queries(SQL_PATH)

    _, yearly = fetch_query(conn, queries["yearly_trends"])
    _, regional = fetch_query(conn, queries["regional_performance"])
    _, subcats = fetch_query(conn, queries["subcategory_profitability"])
    _, discounts = fetch_query(conn, queries["discount_impact"])
    _, dq_summary = fetch_query(conn, queries["data_quality_summary"])

    _, dq_samples = fetch_query(conn, """
        SELECT raw_row_num, order_id, severity, issue_type, details
        FROM data_quality_log
        ORDER BY CASE WHEN issue_type = 'Duplicate Line Item' THEN 1
                      WHEN severity = 'Warning' THEN 2 ELSE 3 END, raw_row_num
        LIMIT 25
    """)
    total_clean, total_loss, min_dt, max_dt = conn.execute("""
        SELECT COUNT(*), SUM(is_loss_order), MIN(order_date), MAX(order_date)
        FROM orders_clean
    """).fetchone()
    conn.close()

    wb = xlsxwriter.Workbook(OUT_FILE)
    wb.set_properties({
        "title": "Retail Sales, Profitability & Discount Analytics BI Report",
        "author": "Edjeason Prado Bilan",
        "comments": "Generated automatically from SQLite ETL pipeline (Superstore Sales dataset)",
    })

    # Calm High-Contrast Operate Palette
    INK = "#0F172A"
    NAVY = "#0F2942"
    MUTED = "#475569"
    TINT = "#F8FAFC"
    SLATE = "#F1F5F9"
    BORDER = "#CBD5E1"
    RED_TXT, RED_BG = "#991B1B", "#FEE2E2"
    AMB_TXT, AMB_BG = "#92400E", "#FEF3C7"
    GRN_TXT, GRN_BG = "#166534", "#DCFCE7"

    FONT = "Segoe UI"

    # Typography & Cell Formats
    f_title = wb.add_format({"font_name": FONT, "font_size": 16, "bold": True, "font_color": INK, "valign": "vcenter"})
    f_sub = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": MUTED, "valign": "vcenter", "bottom": 2, "bottom_color": INK})
    f_sec = wb.add_format({"font_name": FONT, "font_size": 10.5, "bold": True, "font_color": INK, "valign": "vcenter"})
    f_hdr = wb.add_format({"font_name": FONT, "font_size": 9, "bold": True, "font_color": "#FFFFFF", "bg_color": NAVY, "align": "center", "valign": "vcenter", "text_wrap": True, "border": 1, "border_color": NAVY})
    f_cell = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "valign": "vcenter", "border": 1, "border_color": BORDER})
    f_ctr = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "center", "valign": "vcenter", "border": 1, "border_color": BORDER})
    f_int = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "#,##0", "border": 1, "border_color": BORDER})
    f_curr = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "$#,##0;($#,##0);\"-\"", "border": 1, "border_color": BORDER})
    f_pct = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "0.0%", "border": 1, "border_color": BORDER})
    f_dec = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "0.00", "border": 1, "border_color": BORDER})

    f_tot_lbl = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SLATE, "valign": "vcenter", "border": 1, "border_color": BORDER})
    f_tot_int = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SLATE, "align": "right", "valign": "vcenter", "num_format": "#,##0", "border": 1, "border_color": BORDER})
    f_tot_curr = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SLATE, "align": "right", "valign": "vcenter", "num_format": "$#,##0;($#,##0);\"-\"", "border": 1, "border_color": BORDER})
    f_tot_pct = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SLATE, "align": "right", "valign": "vcenter", "num_format": "0.0%", "border": 1, "border_color": BORDER})
    f_tot_dec = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SLATE, "align": "right", "valign": "vcenter", "num_format": "0.00", "border": 1, "border_color": BORDER})

    # Typographic KPI Strip Formats (unboxed, hairline top/bottom)
    f_kpi_lbl = wb.add_format({"font_name": FONT, "font_size": 8.5, "bold": True, "font_color": MUTED, "align": "center", "valign": "vcenter", "top": 1, "top_color": BORDER})
    f_kpi_curr = wb.add_format({"font_name": FONT, "font_size": 18, "bold": True, "font_color": INK, "align": "center", "valign": "vcenter", "num_format": "$#,##0", "bottom": 1, "bottom_color": BORDER})
    f_kpi_pct = wb.add_format({"font_name": FONT, "font_size": 18, "bold": True, "font_color": GRN_TXT, "align": "center", "valign": "vcenter", "num_format": "0.0%", "bottom": 1, "bottom_color": BORDER})
    f_kpi_red = wb.add_format({"font_name": FONT, "font_size": 18, "bold": True, "font_color": RED_TXT, "align": "center", "valign": "vcenter", "num_format": "$#,##0;($#,##0)", "bottom": 1, "bottom_color": BORDER})
    f_kpi_int = wb.add_format({"font_name": FONT, "font_size": 18, "bold": True, "font_color": AMB_TXT, "align": "center", "valign": "vcenter", "num_format": "#,##0", "bottom": 1, "bottom_color": BORDER})

    f_callout = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "bg_color": TINT, "valign": "vcenter", "text_wrap": True, "border": 1, "border_color": BORDER})
    f_code = wb.add_format({"font_name": "Consolas", "font_size": 9, "font_color": INK, "bg_color": TINT, "valign": "top", "text_wrap": True, "border": 1, "border_color": BORDER})

    cf_red = wb.add_format({"bg_color": RED_BG, "font_color": RED_TXT, "bold": True})
    cf_amb = wb.add_format({"bg_color": AMB_BG, "font_color": AMB_TXT, "bold": True})
    cf_grn = wb.add_format({"bg_color": GRN_BG, "font_color": GRN_TXT, "bold": True})

    # Worksheets
    ws_dash = wb.add_worksheet("Executive_Dashboard")
    ws_reg = wb.add_worksheet("Regional_and_Products")
    ws_dq = wb.add_worksheet("Data_Quality_Audit")
    ws_sql = wb.add_worksheet("SQL_Queries_Used")

    ws_dash.set_tab_color("#0F2942")
    ws_reg.set_tab_color("#1D4ED8")
    ws_dq.set_tab_color("#D97706")
    ws_sql.set_tab_color("#475569")

    for ws in (ws_dash, ws_reg, ws_dq, ws_sql):
        ws.hide_gridlines(2)

    # =========================================================================
    # TAB 1: Executive_Dashboard
    # =========================================================================
    ws_dash.merge_range("A1:L1", "Retail Sales, Profitability & Discount Analytics", f_title)
    ws_dash.merge_range(
        "A2:L2",
        f"Automated Python + SQLite + Excel BI Pipeline  ·  {total_clean:,} Validated Line Items ({min_dt} to {max_dt})  ·  Public Superstore Dataset",
        f_sub,
    )
    ws_dash.set_row(0, 28)
    ws_dash.set_row(1, 20)
    ws_dash.set_row(2, 10)
    ws_dash.set_row(3, 18)
    ws_dash.set_row(4, 30)
    ws_dash.set_row(5, 14)

    # Typographic KPI Strip (Live formulas linked to tables below!)
    ws_dash.merge_range("A4:B4", "Total Revenue", f_kpi_lbl)
    ws_dash.merge_range("A5:B5", "=C13", f_kpi_curr)

    ws_dash.merge_range("C4:D4", "Total Net Profit", f_kpi_lbl)
    ws_dash.merge_range("C5:D5", "=D13", f_kpi_curr)

    ws_dash.merge_range("E4:F4", "Overall Profit Margin", f_kpi_lbl)
    ws_dash.merge_range("E5:F5", "=IF(C13>0,D13/C13,0)", f_kpi_pct)

    ws_dash.merge_range("G4:I4", "Profit Lost on >20% Discounts", f_kpi_lbl)
    ws_dash.merge_range("G5:I5", "=D19+D20", f_kpi_red)

    ws_dash.merge_range("J4:L4", "Loss-Making Line Items", f_kpi_lbl)
    ws_dash.merge_range("J5:L5", total_loss, f_kpi_int)

    # Table 1: Year-over-Year Performance (Rows 7-13, Cols A-F)
    ws_dash.merge_range("A7:F7", "Year-over-Year Performance", f_sec)
    ws_dash.set_row(6, 22)
    ws_dash.set_row(7, 28)
    ws_dash.write_row("A8", ["Year", "Orders", "Total Sales", "Total Profit", "Margin %", "Avg Ship Days"], f_hdr)
    for i, row in enumerate(yearly):
        r0 = 8 + i  # Excel rows 9..12
        yr, orders, _, sales, profit, margin, ship_d, _ = row
        ws_dash.write(r0, 0, yr, f_ctr)
        ws_dash.write(r0, 1, orders, f_int)
        ws_dash.write(r0, 2, sales, f_curr)
        ws_dash.write(r0, 3, profit, f_curr)
        ws_dash.write_formula(r0, 4, f"=IF(C{r0+1}>0,D{r0+1}/C{r0+1},0)", f_pct)
        ws_dash.write(r0, 5, ship_d, f_dec)
        ws_dash.set_row(r0, 20)

    # Totals Row (Row 13)
    ws_dash.write("A13", "Total / Avg", f_tot_lbl)
    ws_dash.write_formula("B13", "=SUM(B9:B12)", f_tot_int)
    ws_dash.write_formula("C13", "=SUM(C9:C12)", f_tot_curr)
    ws_dash.write_formula("D13", "=SUM(D9:D12)", f_tot_curr)
    ws_dash.write_formula("E13", "=IF(C13>0,D13/C13,0)", f_tot_pct)
    ws_dash.write_formula("F13", "=AVERAGE(F9:F12)", f_tot_dec)
    ws_dash.set_row(12, 22)

    # Table 2: Discount Tier Impact (Rows 15-21, Cols A-F)
    ws_dash.set_row(13, 12)
    ws_dash.merge_range("A15:F15", "Discount Tier Impact on Profitability (SQL CTE Analysis)", f_sec)
    ws_dash.set_row(14, 22)
    ws_dash.set_row(15, 28)
    ws_dash.write_row("A16", ["Discount Tier", "Line Items", "Total Sales", "Total Profit", "Margin %", "Loss Rate %"], f_hdr)
    for i, row in enumerate(discounts):
        r0 = 16 + i  # Excel rows 17..20
        tier, items, sales, profit, margin, loss_r = row
        ws_dash.write(r0, 0, tier, f_cell)
        ws_dash.write(r0, 1, items, f_int)
        ws_dash.write(r0, 2, sales, f_curr)
        ws_dash.write(r0, 3, profit, f_curr)
        ws_dash.write_formula(r0, 4, f"=IF(C{r0+1}>0,D{r0+1}/C{r0+1},0)", f_pct)
        ws_dash.write(r0, 5, loss_r / 100.0, f_pct)
        ws_dash.set_row(r0, 21)

    ws_dash.conditional_format("D17:D20", {"type": "cell", "criteria": "<", "value": 0, "format": cf_red})
    ws_dash.conditional_format("D17:D20", {"type": "cell", "criteria": ">", "value": 0, "format": cf_grn})
    ws_dash.conditional_format("F17:F20", {"type": "cell", "criteria": ">=", "value": 0.5, "format": cf_red})

    # Executive Recommendation Callout (Rows 23-26, Cols A-F)
    ws_dash.set_row(21, 10)
    ws_dash.merge_range("A23:F23", "Key Finding & Recommended Action", f_sec)
    ws_dash.merge_range(
        "A24:F26",
        "Orders discounted above 20% exhibit a 90%–100% loss rate, eroding $135,364 in net profit across 1,392 line items. "
        "Central Region averages 24.0% discounting (more than 2x West), dragging its margin to 7.9%. "
        "Action: Cap standard discounts at 20% and require manager approval for Furniture (Tables & Bookcases) markdowns.",
        f_callout,
    )
    for r in (23, 24, 25):
        ws_dash.set_row(r, 20)

    # 2 Native Excel Charts (Cols H-L, generous spacing from tables)
    ch1 = wb.add_chart({"type": "column"})
    ch1.add_series({
        "name": "Total Sales",
        "categories": "=Executive_Dashboard!$A$9:$A$12",
        "values": "=Executive_Dashboard!$C$9:$C$12",
        "fill": {"color": "#93C5FD"},
        "data_labels": {"value": False},
    })
    ch1.add_series({
        "name": "Total Profit",
        "categories": "=Executive_Dashboard!$A$9:$A$12",
        "values": "=Executive_Dashboard!$D$9:$D$12",
        "fill": {"color": NAVY},
        "data_labels": {"value": True, "num_format": "$#,##0"},
    })
    ch1.set_title({"name": "Annual Revenue vs. Net Profit (2015–2018)", "name_font": {"name": FONT, "size": 10.5, "bold": True, "color": INK}})
    ch1.set_y_axis({"num_format": "$#,##0", "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch1.set_legend({"position": "bottom", "font": {"name": FONT, "size": 9}})
    ch1.set_chartarea({"border": {"color": BORDER}})
    ch1.set_size({"width": 520, "height": 270})
    ws_dash.insert_chart("H7", ch1)

    ch2 = wb.add_chart({"type": "bar"})
    ch2.add_series({
        "name": "Net Profit ($)",
        "categories": "=Executive_Dashboard!$A$17:$A$20",
        "values": "=Executive_Dashboard!$D$17:$D$20",
        "points": [
            {"fill": {"color": "#16A34A"}},
            {"fill": {"color": "#60A5FA"}},
            {"fill": {"color": "#F59E0B"}},
            {"fill": {"color": "#DC2626"}},
        ],
        "data_labels": {"value": True, "num_format": "$#,##0;($#,##0)"},
    })
    ch2.set_title({"name": "Net Profit by Discount Tier (The 20% Cliff)", "name_font": {"name": FONT, "size": 10.5, "bold": True, "color": INK}})
    ch2.set_x_axis({"num_format": "$#,##0", "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch2.set_legend({"none": True})
    ch2.set_chartarea({"border": {"color": BORDER}})
    ch2.set_size({"width": 520, "height": 270})
    ws_dash.insert_chart("H21", ch2)

    dash_widths = [24, 11, 14, 14, 11, 14, 3, 14, 14, 14, 14, 14]
    for ci, w in enumerate(dash_widths):
        ws_dash.set_column(ci, ci, w)

    # =========================================================================
    # TAB 2: Regional_and_Products
    # =========================================================================
    ws_reg.merge_range("A1:I1", "Regional Efficiency & Product Sub-Category Profitability", f_title)
    ws_reg.merge_range("A2:I2", "Ranked by profitability to isolate loss-making categories and high-discount regions", f_sub)
    ws_reg.set_row(0, 28)
    ws_reg.set_row(1, 20)
    ws_reg.set_row(2, 10)

    ws_reg.merge_range("A4:H4", "Regional Performance Summary", f_sec)
    ws_reg.set_row(4, 26)
    ws_reg.write_row("A5", ["Region", "Orders", "Total Sales", "Total Profit", "Margin %", "Avg Discount %", "Avg Ship Days", "Loss Items"], f_hdr)
    for i, row in enumerate(regional):
        r0 = 5 + i  # Excel rows 6..9
        reg, orders, sales, profit, margin, disc, ship_d, loss_i = row
        ws_reg.write(r0, 0, reg, f_cell)
        ws_reg.write(r0, 1, orders, f_int)
        ws_reg.write(r0, 2, sales, f_curr)
        ws_reg.write(r0, 3, profit, f_curr)
        ws_reg.write_formula(r0, 4, f"=IF(C{r0+1}>0,D{r0+1}/C{r0+1},0)", f_pct)
        ws_reg.write(r0, 5, disc / 100.0, f_pct)
        ws_reg.write(r0, 6, ship_d, f_dec)
        ws_reg.write(r0, 7, loss_i, f_int)
        ws_reg.set_row(r0, 20)

    ws_reg.conditional_format("E6:E9", {"type": "cell", "criteria": "<", "value": 0.10, "format": cf_amb})
    ws_reg.conditional_format("F6:F9", {"type": "cell", "criteria": ">=", "value": 0.20, "format": cf_red})

    # Sub-Category Table (Rows 12..30)
    ws_reg.merge_range("A12:H12", "Sub-Category Profitability Ranking (Worst Loss Drivers First)", f_sec)
    ws_reg.set_row(12, 26)
    ws_reg.write_row("A13", ["Category", "Sub-Category", "Line Items", "Total Sales", "Total Profit", "Margin %", "Avg Discount %", "Loss Items"], f_hdr)
    for i, row in enumerate(subcats):
        r0 = 13 + i  # Excel rows 14..30
        cat, sub, items, sales, profit, margin, disc, loss_i = row
        ws_reg.write(r0, 0, cat, f_cell)
        ws_reg.write(r0, 1, sub, f_cell)
        ws_reg.write(r0, 2, items, f_int)
        ws_reg.write(r0, 3, sales, f_curr)
        ws_reg.write(r0, 4, profit, f_curr)
        ws_reg.write_formula(r0, 5, f"=IF(D{r0+1}>0,E{r0+1}/D{r0+1},0)", f_pct)
        ws_reg.write(r0, 6, disc / 100.0, f_pct)
        ws_reg.write(r0, 7, loss_i, f_int)
        ws_reg.set_row(r0, 19)

    ws_reg.conditional_format("E14:E30", {"type": "cell", "criteria": "<", "value": 0, "format": cf_red})
    ws_reg.conditional_format("F14:F30", {"type": "cell", "criteria": "<", "value": 0, "format": cf_red})
    ws_reg.conditional_format("F14:F30", {"type": "cell", "criteria": ">=", "value": 0.25, "format": cf_grn})

    # Chart on Regional_and_Products: Regional Profit Margin vs Avg Discount
    ch3 = wb.add_chart({"type": "column"})
    ch3.add_series({
        "name": "Profit Margin %",
        "categories": "=Regional_and_Products!$A$6:$A$9",
        "values": "=Regional_and_Products!$E$6:$E$9",
        "fill": {"color": "#16A34A"},
        "data_labels": {"value": True, "num_format": "0.0%"},
    })
    ch3.add_series({
        "name": "Avg Discount %",
        "categories": "=Regional_and_Products!$A$6:$A$9",
        "values": "=Regional_and_Products!$F$6:$F$9",
        "fill": {"color": "#DC2626"},
        "data_labels": {"value": True, "num_format": "0.0%"},
    })
    ch3.set_title({"name": "Regional Profit Margin vs. Avg Discount (%)", "name_font": {"name": FONT, "size": 10.5, "bold": True, "color": INK}})
    ch3.set_y_axis({"num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch3.set_legend({"position": "bottom"})
    ch3.set_chartarea({"border": {"color": BORDER}})
    ch3.set_size({"width": 480, "height": 290})
    ws_reg.insert_chart("J5", ch3)

    reg_widths = [18, 16, 13, 14, 14, 14, 14, 12, 3]
    for ci, w in enumerate(reg_widths):
        ws_reg.set_column(ci, ci, w)
    ws_reg.freeze_panes(5, 0)

    # =========================================================================
    # TAB 3: Data_Quality_Audit
    # =========================================================================
    ws_dq.merge_range("A1:E1", "Automated ETL Data Quality Audit Log", f_title)
    ws_dq.merge_range("A2:E2", "Every malformed, duplicate, or imputed record caught during Python ETL ingestion of superstore.csv", f_sub)
    ws_dq.set_row(0, 28)
    ws_dq.set_row(1, 20)
    ws_dq.set_row(2, 10)

    ws_dq.merge_range("A4:E4", "Audit Summary by Issue Type", f_sec)
    ws_dq.set_row(4, 24)
    ws_dq.write_row("A5", ["Severity", "Issue Type", "Affected Rows", "First CSV Line", "Last CSV Line"], f_hdr)
    for i, row in enumerate(dq_summary):
        r0 = 5 + i
        ws_dq.write(r0, 0, row[0], f_ctr)
        ws_dq.write(r0, 1, row[1], f_cell)
        ws_dq.write(r0, 2, row[2], f_int)
        ws_dq.write(r0, 3, row[3], f_int)
        ws_dq.write(r0, 4, row[4], f_int)
        ws_dq.set_row(r0, 20)

    ws_dq.conditional_format("A6:A8", {"type": "cell", "criteria": "equal to", "value": '"Rejected"', "format": cf_red})
    ws_dq.conditional_format("A6:A8", {"type": "cell", "criteria": "equal to", "value": '"Warning"', "format": cf_amb})

    ws_dq.merge_range("A11:E11", "Sample Quarantined & Flagged Records (First 25)", f_sec)
    ws_dq.set_row(11, 24)
    ws_dq.write_row("A12", ["CSV Row #", "Order ID", "Severity", "Issue Type", "Audit Details"], f_hdr)
    for i, row in enumerate(dq_samples):
        r0 = 12 + i
        ws_dq.write(r0, 0, row[0], f_ctr)
        ws_dq.write(r0, 1, row[1], f_ctr)
        ws_dq.write(r0, 2, row[2], f_ctr)
        ws_dq.write(r0, 3, row[3], f_cell)
        ws_dq.write(r0, 4, row[4], f_cell)
        ws_dq.set_row(r0, 19)

    ws_dq.conditional_format("C13:C37", {"type": "cell", "criteria": "equal to", "value": '"Rejected"', "format": cf_red})
    ws_dq.conditional_format("C13:C37", {"type": "cell", "criteria": "equal to", "value": '"Warning"', "format": cf_amb})

    for ci, w in enumerate([13, 18, 14, 24, 52]):
        ws_dq.set_column(ci, ci, w)

    # =========================================================================
    # TAB 4: SQL_Queries_Used
    # =========================================================================
    ws_sql.merge_range("A1:B1", "Analytical SQL Queries Executed by This Pipeline", f_title)
    ws_sql.merge_range("A2:B2", "Reproducible SQLite queries from 02_kpi_queries.sql powering all tables and charts", f_sub)
    ws_sql.set_row(0, 28)
    ws_sql.set_row(1, 20)
    ws_sql.set_row(2, 10)
    ws_sql.write_row("A4", ["Query Name", "SQL Statement"], f_hdr)
    ws_sql.set_row(3, 24)

    for i, (qname, qtext) in enumerate(queries.items()):
        r0 = 4 + i
        ws_sql.write(r0, 0, qname, f_tot_lbl)
        ws_sql.write(r0, 1, qtext, f_code)
        line_cnt = qtext.count("\n") + 1
        ws_sql.set_row(r0, max(60, line_cnt * 13.5))

    ws_sql.set_column("A:A", 26)
    ws_sql.set_column("B:B", 95)

    wb.close()
    print(f"Successfully built BI Report: {OUT_FILE}")


if __name__ == "__main__":
    build_report()
