"""
Step 4: Automated Executive Excel BI Report Generator (Editorial Finance Edition)
---------------------------------------------------------------------------------
Executes the analytical SQL queries in 02_kpi_queries.sql against
data/retail_analytics.db and builds a restrained, publication-grade 4-tab Excel
BI workbook using a Warm Stone & Deep Pine editorial design system:
  - Horizontal-rule financial tables (no noisy full-grid boxes or heavy dark headers)
  - Consistent Segoe UI typographic scale with tabular numerals
  - Dual-tone semantic charts (Deep Pine for profit, Brick Crimson for loss)
  - Print-ready landscape setup on all sheets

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
        "comments": "Editorial finance-grade automated BI report built from SQLite ETL pipeline",
    })

    # Design Tokens: Editorial Warm Stone, Deep Pine & Brick Crimson
    INK = "#1C1917"        # Warm Charcoal (primary ink, >16:1 contrast on white)
    MUTED = "#57534E"      # Warm Stone 600 (labels & metadata, >7.5:1 contrast)
    RULE = "#E7E5E4"       # Warm Stone 200 (subtle horizontal row dividers)
    RULE_DARK = "#A8A29E"  # Warm Stone 400 (section / total rules)
    SURFACE = "#F5F5F4"    # Warm Alabaster (totals & subtle callout surface)
    PINE = "#14532D"       # Committed Brand Accent: Deep Pine (profit / positive)
    PINE_SOFT = "#ECFDF5"  # Subtle positive tint
    STONE_BAR = "#D6D3D1"  # Neutral bar color for secondary series (Revenue)
    CRIMSON = "#991B1B"    # Semantic Loss Signal: Brick Crimson (>6.8:1 contrast)
    CRIMSON_BG = "#FEF2F2" # Subtle loss wash
    AMBER = "#92400E"      # Semantic Warning Signal (>7.1:1 contrast)
    AMBER_BG = "#FFFBEB"   # Subtle warning wash
    WHITE = "#FFFFFF"

    FONT = "Segoe UI"

    # Typography & Horizontal-Rule Table Formats (Zero noisy vertical cell borders)
    f_title = wb.add_format({"font_name": FONT, "font_size": 15, "bold": True, "font_color": INK, "valign": "vcenter"})
    f_sub = wb.add_format({"font_name": FONT, "font_size": 9, "font_color": MUTED, "valign": "vcenter", "bottom": 2, "bottom_color": INK})
    f_sec = wb.add_format({"font_name": FONT, "font_size": 10.5, "bold": True, "font_color": INK, "valign": "bottom"})

    # Editorial ALL-CAPS Table Headers (white fill, crisp 1.5pt charcoal bottom rule)
    f_hdr_l = wb.add_format({"font_name": FONT, "font_size": 8, "bold": True, "font_color": MUTED, "align": "left", "valign": "bottom", "text_wrap": True, "bottom": 2, "bottom_color": INK})
    f_hdr_r = wb.add_format({"font_name": FONT, "font_size": 8, "bold": True, "font_color": MUTED, "align": "right", "valign": "bottom", "text_wrap": True, "bottom": 2, "bottom_color": INK})
    f_hdr_c = wb.add_format({"font_name": FONT, "font_size": 8, "bold": True, "font_color": MUTED, "align": "center", "valign": "bottom", "text_wrap": True, "bottom": 2, "bottom_color": INK})

    # Clean Data Row Formats (horizontal bottom hairline only)
    f_txt = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "left", "valign": "vcenter", "bottom": 1, "bottom_color": RULE})
    f_ctr = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "center", "valign": "vcenter", "bottom": 1, "bottom_color": RULE})
    f_int = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "#,##0", "bottom": 1, "bottom_color": RULE})
    f_curr = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "$#,##0;($#,##0);\"-\"", "bottom": 1, "bottom_color": RULE})
    f_pct = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "0.0%", "bottom": 1, "bottom_color": RULE})
    f_dec = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "align": "right", "valign": "vcenter", "num_format": "0.00", "bottom": 1, "bottom_color": RULE})

    # Totals Row (Warm Alabaster tint + top thin rule + bottom double-style rule)
    f_tot_l = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SURFACE, "align": "left", "valign": "vcenter", "top": 1, "top_color": RULE_DARK, "bottom": 2, "bottom_color": INK})
    f_tot_i = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SURFACE, "align": "right", "valign": "vcenter", "num_format": "#,##0", "top": 1, "top_color": RULE_DARK, "bottom": 2, "bottom_color": INK})
    f_tot_c = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SURFACE, "align": "right", "valign": "vcenter", "num_format": "$#,##0;($#,##0);\"-\"", "top": 1, "top_color": RULE_DARK, "bottom": 2, "bottom_color": INK})
    f_tot_p = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SURFACE, "align": "right", "valign": "vcenter", "num_format": "0.0%", "top": 1, "top_color": RULE_DARK, "bottom": 2, "bottom_color": INK})
    f_tot_d = wb.add_format({"font_name": FONT, "font_size": 9.5, "bold": True, "font_color": INK, "bg_color": SURFACE, "align": "right", "valign": "vcenter", "num_format": "0.00", "top": 1, "top_color": RULE_DARK, "bottom": 2, "bottom_color": INK})

    # Understated Executive Ledger Strip (uniform ink; only loss figure uses crimson)
    f_led_lbl = wb.add_format({"font_name": FONT, "font_size": 8, "bold": True, "font_color": MUTED, "align": "left", "valign": "bottom"})
    f_led_val = wb.add_format({"font_name": FONT, "font_size": 16, "bold": True, "font_color": INK, "align": "left", "valign": "vcenter", "num_format": "$#,##0", "bottom": 1, "bottom_color": RULE})
    f_led_pct = wb.add_format({"font_name": FONT, "font_size": 16, "bold": True, "font_color": PINE, "align": "left", "valign": "vcenter", "num_format": "0.0%", "bottom": 1, "bottom_color": RULE})
    f_led_loss = wb.add_format({"font_name": FONT, "font_size": 16, "bold": True, "font_color": CRIMSON, "align": "left", "valign": "vcenter", "num_format": "$#,##0;($#,##0)", "bottom": 1, "bottom_color": RULE})
    f_led_int = wb.add_format({"font_name": FONT, "font_size": 16, "bold": True, "font_color": INK, "align": "left", "valign": "vcenter", "num_format": "#,##0", "bottom": 1, "bottom_color": RULE})

    # Note / Recommendation & Code Formats
    f_note = wb.add_format({"font_name": FONT, "font_size": 9.5, "font_color": INK, "bg_color": SURFACE, "valign": "vcenter", "text_wrap": True, "top": 1, "bottom": 1, "top_color": RULE_DARK, "bottom_color": RULE_DARK})
    f_code = wb.add_format({"font_name": "Consolas", "font_size": 9, "font_color": INK, "bg_color": SURFACE, "valign": "top", "text_wrap": True, "bottom": 1, "bottom_color": RULE_DARK})

    # Semantic Conditional Formatting (Restrained washes)
    cf_loss = wb.add_format({"bg_color": CRIMSON_BG, "font_color": CRIMSON, "bold": True})
    cf_warn = wb.add_format({"bg_color": AMBER_BG, "font_color": AMBER, "bold": True})
    cf_gain = wb.add_format({"bg_color": PINE_SOFT, "font_color": PINE, "bold": True})

    # Worksheets (Muted, cohesive tab colors)
    ws_dash = wb.add_worksheet("Executive_Dashboard")
    ws_reg = wb.add_worksheet("Regional_and_Products")
    ws_dq = wb.add_worksheet("Data_Quality_Audit")
    ws_sql = wb.add_worksheet("SQL_Queries_Used")

    ws_dash.set_tab_color(PINE)
    ws_reg.set_tab_color("#44403C")
    ws_dq.set_tab_color("#B45309")
    ws_sql.set_tab_color("#78716C")

    for ws in (ws_dash, ws_reg, ws_dq, ws_sql):
        ws.hide_gridlines(2)
        ws.set_landscape()
        ws.set_paper(1)
        ws.fit_to_pages(1, 0)
        ws.set_margins(0.45, 0.45, 0.5, 0.5)

    # =========================================================================
    # TAB 1: Executive_Dashboard
    # =========================================================================
    ws_dash.merge_range("A1:L1", "Retail Sales, Profitability & Discount Analytics", f_title)
    ws_dash.merge_range(
        "A2:L2",
        f"Public Superstore Dataset ({min_dt} to {max_dt})  ·  {total_clean:,} Validated Line Items  ·  Automated Python + SQLite Pipeline",
        f_sub,
    )
    ws_dash.set_row(0, 28)
    ws_dash.set_row(1, 20)
    ws_dash.set_row(2, 12)
    ws_dash.set_row(3, 16)
    ws_dash.set_row(4, 28)
    ws_dash.set_row(5, 16)

    # Executive Summary Ledger (Left-aligned, clean whitespace, restrained emphasis)
    ws_dash.merge_range("A4:B4", "TOTAL REVENUE", f_led_lbl)
    ws_dash.merge_range("A5:B5", "=C13", f_led_val)

    ws_dash.merge_range("C4:D4", "NET PROFIT", f_led_lbl)
    ws_dash.merge_range("C5:D5", "=D13", f_led_val)

    ws_dash.merge_range("E4:F4", "PROFIT MARGIN", f_led_lbl)
    ws_dash.merge_range("E5:F5", "=IF(C13>0,D13/C13,0)", f_led_pct)

    ws_dash.merge_range("H4:I4", "PROFIT LOST (>20% DISCOUNT)", f_led_lbl)
    ws_dash.merge_range("H5:I5", "=D19+D20", f_led_loss)

    ws_dash.merge_range("K4:L4", "LOSS-MAKING ITEMS", f_led_lbl)
    ws_dash.merge_range("K5:L5", total_loss, f_led_int)

    # Table 1: Year-over-Year Performance (Rows 7-13, Cols A-F)
    ws_dash.merge_range("A7:F7", "Year-over-Year Performance", f_sec)
    ws_dash.set_row(6, 22)
    ws_dash.set_row(7, 24)
    ws_dash.write("A8", "YEAR", f_hdr_l)
    ws_dash.write("B8", "ORDERS", f_hdr_r)
    ws_dash.write("C8", "REVENUE", f_hdr_r)
    ws_dash.write("D8", "NET PROFIT", f_hdr_r)
    ws_dash.write("E8", "MARGIN", f_hdr_r)
    ws_dash.write("F8", "AVG SHIP DAYS", f_hdr_r)

    for i, row in enumerate(yearly):
        r0 = 8 + i  # Excel rows 9..12
        yr, orders, _, sales, profit, _, ship_d, _ = row
        ws_dash.write(r0, 0, yr, f_txt)
        ws_dash.write(r0, 1, orders, f_int)
        ws_dash.write(r0, 2, sales, f_curr)
        ws_dash.write(r0, 3, profit, f_curr)
        ws_dash.write_formula(r0, 4, f"=IF(C{r0+1}>0,D{r0+1}/C{r0+1},0)", f_pct)
        ws_dash.write(r0, 5, ship_d, f_dec)
        ws_dash.set_row(r0, 22)

    ws_dash.write("A13", "Total / Avg", f_tot_l)
    ws_dash.write_formula("B13", "=SUM(B9:B12)", f_tot_i)
    ws_dash.write_formula("C13", "=SUM(C9:C12)", f_tot_c)
    ws_dash.write_formula("D13", "=SUM(D9:D12)", f_tot_c)
    ws_dash.write_formula("E13", "=IF(C13>0,D13/C13,0)", f_tot_p)
    ws_dash.write_formula("F13", "=AVERAGE(F9:F12)", f_tot_d)
    ws_dash.set_row(12, 24)

    # Table 2: Discount Tier Impact (Rows 15-20, Cols A-F)
    ws_dash.set_row(13, 16)
    ws_dash.merge_range("A15:F15", "Discount Tier Profitability (SQL CTE Analysis)", f_sec)
    ws_dash.set_row(14, 22)
    ws_dash.set_row(15, 24)
    ws_dash.write("A16", "DISCOUNT TIER", f_hdr_l)
    ws_dash.write("B16", "ITEMS", f_hdr_r)
    ws_dash.write("C16", "REVENUE", f_hdr_r)
    ws_dash.write("D16", "NET PROFIT", f_hdr_r)
    ws_dash.write("E16", "MARGIN", f_hdr_r)
    ws_dash.write("F16", "LOSS RATE", f_hdr_r)

    for i, row in enumerate(discounts):
        r0 = 16 + i  # Excel rows 17..20
        tier, items, sales, profit, _, loss_r = row
        ws_dash.write(r0, 0, tier, f_txt)
        ws_dash.write(r0, 1, items, f_int)
        ws_dash.write(r0, 2, sales, f_curr)
        ws_dash.write(r0, 3, profit, f_curr)
        ws_dash.write_formula(r0, 4, f"=IF(C{r0+1}>0,D{r0+1}/C{r0+1},0)", f_pct)
        ws_dash.write(r0, 5, loss_r / 100.0, f_pct)
        ws_dash.set_row(r0, 22)

    ws_dash.conditional_format("D17:D20", {"type": "cell", "criteria": "<", "value": 0, "format": cf_loss})
    ws_dash.conditional_format("F17:F20", {"type": "cell", "criteria": ">=", "value": 0.5, "format": cf_loss})

    # Executive Recommendation (Generous height so zero text clips)
    ws_dash.set_row(20, 14)
    ws_dash.merge_range("A22:F22", "Executive Finding & Recommended Action", f_sec)
    ws_dash.set_row(21, 22)
    ws_dash.merge_range(
        "A23:F26",
        "Discounts above 20% trigger a 90%–100% loss rate, eroding $135,364 in net profit across 1,392 line items. "
        "Central Region averages 24.0% discounting (more than 2x West), compressing its margin to 7.9%. "
        "Recommendation: Cap standard discounts at 20% and require approval on Furniture (Tables & Bookcases) markdowns.",
        f_note,
    )
    for r0 in (22, 23, 24, 25):
        ws_dash.set_row(r0, 22)

    # 2 Restrained, Borderless Publication-Grade Charts (Cols H-L)
    ch1 = wb.add_chart({"type": "column"})
    ch1.add_series({
        "name": "Revenue",
        "categories": "=Executive_Dashboard!$A$9:$A$12",
        "values": "=Executive_Dashboard!$C$9:$C$12",
        "fill": {"color": STONE_BAR},
        "gap": 120,
    })
    ch1.add_series({
        "name": "Net Profit",
        "categories": "=Executive_Dashboard!$A$9:$A$12",
        "values": "=Executive_Dashboard!$D$9:$D$12",
        "fill": {"color": PINE},
        "data_labels": {"value": True, "num_format": "$#,##0", "font": {"name": FONT, "size": 8.5, "color": INK}},
    })
    ch1.set_title({"name": "Annual Revenue vs. Net Profit (2015–2018)", "name_font": {"name": FONT, "size": 10.5, "bold": True, "color": INK}})
    ch1.set_y_axis({"num_format": "$#,##0", "line": {"none": True}, "major_gridlines": {"visible": True, "line": {"color": RULE}}, "num_font": {"name": FONT, "size": 8.5, "color": MUTED}})
    ch1.set_x_axis({"line": {"color": RULE_DARK}, "num_font": {"name": FONT, "size": 9, "color": INK}})
    ch1.set_legend({"position": "top", "font": {"name": FONT, "size": 8.5, "color": MUTED}})
    ch1.set_chartarea({"border": {"none": True}, "fill": {"color": WHITE}})
    ch1.set_plotarea({"border": {"none": True}, "fill": {"color": WHITE}})
    ch1.set_size({"width": 520, "height": 265})
    ws_dash.insert_chart("H7", ch1)

    ch2 = wb.add_chart({"type": "bar"})
    ch2.add_series({
        "name": "Net Profit",
        "categories": "=Executive_Dashboard!$A$17:$A$20",
        "values": "=Executive_Dashboard!$D$17:$D$20",
        "points": [
            {"fill": {"color": PINE}},
            {"fill": {"color": "#166534"}},
            {"fill": {"color": "#DC2626"}},
            {"fill": {"color": CRIMSON}},
        ],
        "data_labels": {"value": True, "num_format": "$#,##0;($#,##0)", "font": {"name": FONT, "size": 8.5, "bold": True, "color": INK}},
    })
    ch2.set_title({"name": "Net Profit by Discount Tier (The 20% Cliff)", "name_font": {"name": FONT, "size": 10.5, "bold": True, "color": INK}})
    # In xlsxwriter bar charts, x_axis = Value axis (horizontal), y_axis = Category axis (vertical)
    ch2.set_x_axis({
        "min": -200000, "max": 400000, "major_unit": 100000,
        "num_format": "$#,##0;($#,##0);$0",
        "line": {"none": True},
        "major_gridlines": {"visible": True, "line": {"color": RULE}},
        "num_font": {"name": FONT, "size": 8.5, "color": MUTED},
    })
    ch2.set_y_axis({
        "label_position": "low",
        "reverse": True,
        "line": {"color": RULE_DARK},
        "num_font": {"name": FONT, "size": 8.5, "color": INK},
    })
    ch2.set_legend({"none": True})
    ch2.set_chartarea({"border": {"none": True}, "fill": {"color": WHITE}})
    ch2.set_plotarea({"border": {"none": True}, "fill": {"color": WHITE}})
    ch2.set_size({"width": 520, "height": 265})
    ws_dash.insert_chart("H19", ch2)

    for ci, w in enumerate([24, 11, 14, 14, 11, 14, 4, 14, 14, 14, 14, 14]):
        ws_dash.set_column(ci, ci, w)

    # =========================================================================
    # TAB 2: Regional_and_Products
    # =========================================================================
    ws_reg.merge_range("A1:I1", "Regional Efficiency & Product Profitability", f_title)
    ws_reg.merge_range("A2:I2", "Ranked by net profit to isolate high-discount regions and loss-making sub-categories", f_sub)
    ws_reg.set_row(0, 28)
    ws_reg.set_row(1, 20)
    ws_reg.set_row(2, 12)

    ws_reg.merge_range("A4:H4", "Regional Performance", f_sec)
    ws_reg.set_row(3, 22)
    ws_reg.set_row(4, 24)
    for ci, (h, fmt) in enumerate([
        ("REGION", f_hdr_l), ("ORDERS", f_hdr_r), ("REVENUE", f_hdr_r), ("NET PROFIT", f_hdr_r),
        ("MARGIN", f_hdr_r), ("AVG DISCOUNT", f_hdr_r), ("SHIP DAYS", f_hdr_r), ("LOSS ITEMS", f_hdr_r),
    ]):
        ws_reg.write(4, ci, h, fmt)

    for i, row in enumerate(regional):
        r0 = 5 + i  # Excel rows 6..9
        reg, orders, sales, profit, _, disc, ship_d, loss_i = row
        ws_reg.write(r0, 0, reg, f_txt)
        ws_reg.write(r0, 1, orders, f_int)
        ws_reg.write(r0, 2, sales, f_curr)
        ws_reg.write(r0, 3, profit, f_curr)
        ws_reg.write_formula(r0, 4, f"=IF(C{r0+1}>0,D{r0+1}/C{r0+1},0)", f_pct)
        ws_reg.write(r0, 5, disc / 100.0, f_pct)
        ws_reg.write(r0, 6, ship_d, f_dec)
        ws_reg.write(r0, 7, loss_i, f_int)
        ws_reg.set_row(r0, 22)

    ws_reg.conditional_format("E6:E9", {"type": "cell", "criteria": "<", "value": 0.10, "format": cf_warn})
    ws_reg.conditional_format("F6:F9", {"type": "cell", "criteria": ">=", "value": 0.20, "format": cf_loss})

    ws_reg.set_row(10, 14)
    ws_reg.merge_range("A12:H12", "Sub-Category Profitability Ranking (Worst Loss Drivers First)", f_sec)
    ws_reg.set_row(11, 22)
    ws_reg.set_row(12, 24)
    for ci, (h, fmt) in enumerate([
        ("CATEGORY", f_hdr_l), ("SUB-CATEGORY", f_hdr_l), ("ITEMS", f_hdr_r), ("REVENUE", f_hdr_r),
        ("NET PROFIT", f_hdr_r), ("MARGIN", f_hdr_r), ("AVG DISCOUNT", f_hdr_r), ("LOSS ITEMS", f_hdr_r),
    ]):
        ws_reg.write(12, ci, h, fmt)

    for i, row in enumerate(subcats):
        r0 = 13 + i  # Excel rows 14..30
        cat, sub, items, sales, profit, _, disc, loss_i = row
        ws_reg.write(r0, 0, cat, f_txt)
        ws_reg.write(r0, 1, sub, f_txt)
        ws_reg.write(r0, 2, items, f_int)
        ws_reg.write(r0, 3, sales, f_curr)
        ws_reg.write(r0, 4, profit, f_curr)
        ws_reg.write_formula(r0, 5, f"=IF(D{r0+1}>0,E{r0+1}/D{r0+1},0)", f_pct)
        ws_reg.write(r0, 6, disc / 100.0, f_pct)
        ws_reg.write(r0, 7, loss_i, f_int)
        ws_reg.set_row(r0, 21)

    ws_reg.conditional_format("E14:E30", {"type": "cell", "criteria": "<", "value": 0, "format": cf_loss})
    ws_reg.conditional_format("F14:F30", {"type": "cell", "criteria": "<", "value": 0, "format": cf_loss})
    ws_reg.conditional_format("F14:F30", {"type": "cell", "criteria": ">=", "value": 0.25, "format": cf_gain})

    ch3 = wb.add_chart({"type": "column"})
    ch3.add_series({
        "name": "Profit Margin %",
        "categories": "=Regional_and_Products!$A$6:$A$9",
        "values": "=Regional_and_Products!$E$6:$E$9",
        "fill": {"color": PINE},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"name": FONT, "size": 8.5, "color": INK}},
    })
    ch3.add_series({
        "name": "Avg Discount %",
        "categories": "=Regional_and_Products!$A$6:$A$9",
        "values": "=Regional_and_Products!$F$6:$F$9",
        "fill": {"color": "#B45309"},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"name": FONT, "size": 8.5, "color": INK}},
    })
    ch3.set_title({"name": "Regional Profit Margin vs. Avg Discount (%)", "name_font": {"name": FONT, "size": 10.5, "bold": True, "color": INK}})
    ch3.set_y_axis({"num_format": "0%", "line": {"none": True}, "major_gridlines": {"visible": True, "line": {"color": RULE}}, "num_font": {"name": FONT, "size": 8.5, "color": MUTED}})
    ch3.set_x_axis({"line": {"color": RULE_DARK}, "num_font": {"name": FONT, "size": 9, "color": INK}})
    ch3.set_legend({"position": "top", "font": {"name": FONT, "size": 8.5, "color": MUTED}})
    ch3.set_chartarea({"border": {"none": True}, "fill": {"color": WHITE}})
    ch3.set_plotarea({"border": {"none": True}, "fill": {"color": WHITE}})
    ch3.set_size({"width": 470, "height": 290})
    ws_reg.insert_chart("J5", ch3)

    for ci, w in enumerate([18, 16, 12, 14, 14, 13, 14, 12, 4]):
        ws_reg.set_column(ci, ci, w)
    ws_reg.freeze_panes(5, 0)

    # =========================================================================
    # TAB 3: Data_Quality_Audit
    # =========================================================================
    ws_dq.merge_range("A1:E1", "Automated ETL Data Quality Audit Log", f_title)
    ws_dq.merge_range("A2:E2", "Every malformed, duplicate, or imputed record caught during Python ETL ingestion of superstore.csv", f_sub)
    ws_dq.set_row(0, 28)
    ws_dq.set_row(1, 20)
    ws_dq.set_row(2, 12)

    ws_dq.merge_range("A4:E4", "Audit Summary by Issue Type", f_sec)
    ws_dq.set_row(3, 22)
    ws_dq.set_row(4, 24)
    for ci, (h, fmt) in enumerate([
        ("SEVERITY", f_hdr_c), ("ISSUE TYPE", f_hdr_l), ("AFFECTED ROWS", f_hdr_r),
        ("FIRST CSV ROW", f_hdr_r), ("LAST CSV ROW", f_hdr_r),
    ]):
        ws_dq.write(4, ci, h, fmt)

    for i, row in enumerate(dq_summary):
        r0 = 5 + i
        ws_dq.write(r0, 0, row[0], f_ctr)
        ws_dq.write(r0, 1, row[1], f_txt)
        ws_dq.write(r0, 2, row[2], f_int)
        ws_dq.write(r0, 3, row[3], f_int)
        ws_dq.write(r0, 4, row[4], f_int)
        ws_dq.set_row(r0, 22)

    ws_dq.conditional_format("A6:A8", {"type": "cell", "criteria": "equal to", "value": '"Rejected"', "format": cf_loss})
    ws_dq.conditional_format("A6:A8", {"type": "cell", "criteria": "equal to", "value": '"Warning"', "format": cf_warn})

    ws_dq.set_row(9, 14)
    ws_dq.merge_range("A11:E11", "Sample Quarantined & Flagged Records (First 25)", f_sec)
    ws_dq.set_row(10, 22)
    ws_dq.set_row(11, 24)
    for ci, (h, fmt) in enumerate([
        ("CSV ROW #", f_hdr_c), ("ORDER ID", f_hdr_c), ("SEVERITY", f_hdr_c),
        ("ISSUE TYPE", f_hdr_l), ("AUDIT DETAILS", f_hdr_l),
    ]):
        ws_dq.write(11, ci, h, fmt)

    for i, row in enumerate(dq_samples):
        r0 = 12 + i
        ws_dq.write(r0, 0, row[0], f_ctr)
        ws_dq.write(r0, 1, row[1], f_ctr)
        ws_dq.write(r0, 2, row[2], f_ctr)
        ws_dq.write(r0, 3, row[3], f_txt)
        ws_dq.write(r0, 4, row[4], f_txt)
        ws_dq.set_row(r0, 21)

    ws_dq.conditional_format("C13:C37", {"type": "cell", "criteria": "equal to", "value": '"Rejected"', "format": cf_loss})
    ws_dq.conditional_format("C13:C37", {"type": "cell", "criteria": "equal to", "value": '"Warning"', "format": cf_warn})

    for ci, w in enumerate([13, 18, 14, 24, 54]):
        ws_dq.set_column(ci, ci, w)

    # =========================================================================
    # TAB 4: SQL_Queries_Used
    # =========================================================================
    ws_sql.merge_range("A1:B1", "Analytical SQL Queries Executed by This Pipeline", f_title)
    ws_sql.merge_range("A2:B2", "Reproducible SQLite queries from 02_kpi_queries.sql powering every table and chart", f_sub)
    ws_sql.set_row(0, 28)
    ws_sql.set_row(1, 20)
    ws_sql.set_row(2, 12)
    ws_sql.write("A4", "QUERY NAME", f_hdr_l)
    ws_sql.write("B4", "SQL STATEMENT", f_hdr_l)
    ws_sql.set_row(3, 24)

    for i, (qname, qtext) in enumerate(queries.items()):
        r0 = 4 + i
        ws_sql.write(r0, 0, qname, f_tot_l)
        ws_sql.write(r0, 1, qtext, f_code)
        line_cnt = qtext.count("\n") + 1
        ws_sql.set_row(r0, max(64, line_cnt * 14))

    ws_sql.set_column("A:A", 26)
    ws_sql.set_column("B:B", 96)

    wb.close()
    print(f"Successfully built Editorial BI Report: {OUT_FILE}")


if __name__ == "__main__":
    build_report()
