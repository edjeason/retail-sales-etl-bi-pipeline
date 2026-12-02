"""
Step 2: Python ETL Pipeline — Clean Superstore CSV & Load into SQLite
---------------------------------------------------------------------
Reads raw retail order CSV, validates every record, quarantines malformed rows
into a Data Quality Audit table, standardizes dates & derived KPIs (shipping
lead time, profit margin %, loss flag), and loads clean data into SQLite.

Author: Edjeason Prado Bilan
"""

import csv
import os
import sqlite3
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RAW_CSV = os.path.join(BASE_DIR, "data", "raw", "superstore.csv")
DB_PATH = os.path.join(BASE_DIR, "data", "retail_analytics.db")

REQUIRED_FIELDS = [
    "Row ID", "Order ID", "Order Date", "Ship Date", "Ship Mode",
    "Customer ID", "Segment", "Region", "Category", "Sub-Category",
    "Product Name", "Sales", "Quantity", "Discount", "Profit",
]


def parse_date(val: str) -> datetime | None:
    """Parse MM/DD/YYYY or YYYY-MM-DD date strings safely."""
    text = (val or "").strip()
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m-%d-%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def parse_float(val: str) -> float | None:
    try:
        return float((val or "").strip())
    except ValueError:
        return None


def init_db(conn: sqlite3.Connection) -> None:
    cur = conn.cursor()
    cur.executescript("""
        DROP TABLE IF EXISTS orders_clean;
        DROP TABLE IF EXISTS data_quality_log;

        CREATE TABLE orders_clean (
            row_id            INTEGER PRIMARY KEY,
            order_id          TEXT NOT NULL,
            order_date        TEXT NOT NULL,
            order_year        INTEGER NOT NULL,
            order_month       TEXT NOT NULL,
            ship_date         TEXT NOT NULL,
            ship_days         INTEGER NOT NULL,
            ship_mode         TEXT NOT NULL,
            customer_id       TEXT NOT NULL,
            customer_name     TEXT,
            segment           TEXT NOT NULL,
            city              TEXT,
            state             TEXT,
            postal_code       TEXT NOT NULL,
            region            TEXT NOT NULL,
            product_id        TEXT,
            category          TEXT NOT NULL,
            sub_category      TEXT NOT NULL,
            product_name      TEXT NOT NULL,
            sales             REAL NOT NULL,
            quantity          INTEGER NOT NULL,
            discount          REAL NOT NULL,
            profit            REAL NOT NULL,
            profit_margin_pct REAL NOT NULL,
            is_loss_order     INTEGER NOT NULL
        );

        CREATE TABLE data_quality_log (
            log_id      INTEGER PRIMARY KEY AUTOINCREMENT,
            raw_row_num INTEGER NOT NULL,
            order_id    TEXT,
            severity    TEXT NOT NULL,
            issue_type  TEXT NOT NULL,
            details     TEXT NOT NULL
        );

        CREATE INDEX idx_orders_month    ON orders_clean(order_month);
        CREATE INDEX idx_orders_region   ON orders_clean(region);
        CREATE INDEX idx_orders_category ON orders_clean(category, sub_category);
    """)
    conn.commit()


def run_etl() -> None:
    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)

    conn = sqlite3.connect(DB_PATH)
    init_db(conn)
    cur = conn.cursor()

    raw_count = 0
    clean_rows = []
    dq_logs = []
    seen_keys = set()

    with open(RAW_CSV, mode="r", encoding="latin-1", newline="") as f:
        reader = csv.DictReader(f)
        for idx, row in enumerate(reader, start=2):  # CSV line 2 = first data row
            raw_count += 1
            oid = (row.get("Order ID") or "").strip()

            # 1. Check required fields
            missing = [k for k in REQUIRED_FIELDS if not (row.get(k) or "").strip()]
            if missing:
                dq_logs.append((
                    idx, oid or "N/A", "Rejected", "Missing Required Fields",
                    f"Missing {len(missing)} required field(s): {', '.join(missing[:5])}"
                ))
                continue

            # 2. Parse & validate dates and numerics
            order_dt = parse_date(row["Order Date"])
            ship_dt = parse_date(row["Ship Date"])
            sales = parse_float(row["Sales"])
            discount = parse_float(row["Discount"])
            profit = parse_float(row["Profit"])
            qty_f = parse_float(row["Quantity"])
            row_id_f = parse_float(row["Row ID"])

            if not order_dt or not ship_dt:
                dq_logs.append((idx, oid, "Rejected", "Invalid Date Format", f"Order='{row['Order Date']}', Ship='{row['Ship Date']}'"))
                continue
            if None in (sales, discount, profit, qty_f, row_id_f) or sales <= 0 or qty_f <= 0:
                dq_logs.append((idx, oid, "Rejected", "Invalid Numeric Value", f"Sales='{row['Sales']}', Qty='{row['Quantity']}', Profit='{row['Profit']}'"))
                continue

            ship_days = (ship_dt - order_dt).days
            if ship_days < 0:
                dq_logs.append((idx, oid, "Rejected", "Negative Shipping Lead Time", f"Ship date precedes order date by {ship_days} days"))
                continue

            # 3. Check exact business-key duplicates
            biz_key = (oid, (row.get("Product ID") or "").strip(), sales, int(qty_f), profit)
            if biz_key in seen_keys:
                dq_logs.append((idx, oid, "Rejected", "Duplicate Line Item", f"Duplicate Order+Product+Sales key: {oid}"))
                continue
            seen_keys.add(biz_key)

            # 4. Handle non-critical missing Postal Code gracefully
            postal = (row.get("Postal Code") or "").strip()
            if not postal:
                postal = "UNKNOWN"
                dq_logs.append((
                    idx, oid, "Warning", "Missing Postal Code",
                    f"Imputed 'UNKNOWN' for {row.get('City', '').strip()}, {row.get('State', '').strip()}"
                ))

            # 5. Enrich with derived KPIs
            margin_pct = round((profit / sales) * 100.0, 2)
            is_loss = 1 if profit < 0 else 0

            clean_rows.append((
                int(row_id_f),
                oid,
                order_dt.strftime("%Y-%m-%d"),
                order_dt.year,
                order_dt.strftime("%Y-%m"),
                ship_dt.strftime("%Y-%m-%d"),
                ship_days,
                row["Ship Mode"].strip(),
                row["Customer ID"].strip(),
                (row.get("Customer Name") or "").strip(),
                row["Segment"].strip(),
                (row.get("City") or "").strip(),
                (row.get("State") or "").strip(),
                postal,
                row["Region"].strip(),
                (row.get("Product ID") or "").strip(),
                row["Category"].strip(),
                row["Sub-Category"].strip(),
                row["Product Name"].strip(),
                round(sales, 2),
                int(qty_f),
                round(discount, 4),
                round(profit, 4),
                margin_pct,
                is_loss,
            ))

    cur.executemany("""
        INSERT INTO orders_clean VALUES (
            ?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?
        )
    """, clean_rows)

    cur.executemany("""
        INSERT INTO data_quality_log (raw_row_num, order_id, severity, issue_type, details)
        VALUES (?,?,?,?,?)
    """, dq_logs)

    conn.commit()

    # Print ETL Verification Summary
    rejected = sum(1 for x in dq_logs if x[2] == "Rejected")
    warnings = sum(1 for x in dq_logs if x[2] == "Warning")
    total_sales, total_profit, loss_cnt, min_dt, max_dt = cur.execute("""
        SELECT ROUND(SUM(sales), 2), ROUND(SUM(profit), 2),
               SUM(is_loss_order), MIN(order_date), MAX(order_date)
        FROM orders_clean
    """).fetchone()

    print("=== ETL PIPELINE COMPLETE ===")
    print(f"Raw CSV rows read      : {raw_count:,}")
    print(f"Clean rows loaded      : {len(clean_rows):,}")
    print(f"Rejected (quarantined) : {rejected:,}")
    print(f"Warnings (imputed)     : {warnings:,}")
    print(f"Date range             : {min_dt} to {max_dt}")
    print(f"Total Sales            : ${total_sales:,.2f}")
    print(f"Total Profit           : ${total_profit:,.2f}")
    print(f"Loss-Making Line Items : {loss_cnt:,}")
    print(f"SQLite DB saved to     : {DB_PATH}")

    conn.close()


if __name__ == "__main__":
    run_etl()
