# Retail Sales, Profitability & Discount Analytics Pipeline

An end-to-end **Python + SQL (SQLite) + Excel** data analytics and reporting automation pipeline built on the public **Superstore Sales** dataset (`10,800` raw rows across `2015–2018`).

One command (`python run_pipeline.py`) ingests the raw CSV, validates and quarantines malformed/duplicate records, loads clean relational tables into SQLite, executes analytical SQL KPI queries, and generates a formatted **4-tab Executive Excel BI Report** with live formulas and native charts.

---

## Business Problem
Raw retail exports frequently contain malformed rows, duplicate entries, and missing fields that break manual spreadsheets. At the same time, high-level revenue totals often hide serious margin erosion from aggressive discounting and unprofitable product lines.

## Key Business Findings (Uncovered via SQL)
1. **The 20% Discount Profitability Cliff:**
   - `0%` discount: **+29.5% margin**, `0.0%` loss rate (`$320,988` profit)
   - `1%–20%` discount: **+11.9% margin**, `13.8%` loss rate (`$100,785` profit)
   - `21%–40%` discount: **-15.3% margin**, **`90.2%` loss rate** (`-$35,805` loss)
   - `>40%` discount: **-77.4% margin**, **`100.0%` loss rate** (`-$99,559` loss)
   - **Recommendation:** Cap unapproved discounts at **20%** to directly address **`$135,364`** in profit leakage.
2. **Regional Outlier:** **Central Region** averages **24.0% discounting** (more than double West's `10.9%`), compressing its profit margin to **7.9%** with `741` loss-making items.
3. **Loss-Driving Products:** Only **3 of 17** sub-categories lose money overall—**Tables** (`-$17,725`), **Bookcases** (`-$3,473`), and **Supplies** (`-$1,189`).
4. **Automated Data Quality Audit:** Caught and quarantined **`806` malformed/incomplete rows** and **`1` exact duplicate line item**, while safely imputing **`11` valid orders** missing postal codes (`"UNKNOWN"`).

---

## Architecture & Tech Stack
- **Language:** Python 3.12 (`csv`, `sqlite3`, `datetime`, `xlsxwriter`)
- **Database & Analytics:** SQLite (`orders_clean`, `data_quality_log` with indexed SQL CTE & aggregation queries)
- **Automated BI Output:** `output/Retail_Sales_BI_Report.xlsx`
  - `Executive_Dashboard` — KPI strip, YoY & Discount Tier tables, 2 native charts, executive recommendation
  - `Regional_and_Products` — Regional & 17-subcategory profitability tables + margin vs. discount chart
  - `Data_Quality_Audit` — Summary & sample quarantined CSV rows with exact line numbers
  - `SQL_Queries_Used` — Full reproducible SQL documentation inside the workbook

## Project Structure
```text
retail_analytics_pipeline/
├── data/
│   ├── raw/superstore.csv          # Raw public dataset (10,800 rows)
│   └── retail_analytics.db         # Generated SQLite database
├── output/
│   └── Retail_Sales_BI_Report.xlsx # Auto-generated 4-tab Excel BI report
├── 01_etl_to_sqlite.py             # Python ETL, validation & audit logger
├── 02_kpi_queries.sql              # Analytical SQL KPI queries (CTEs, CASE, GROUP BY)
├── 03_build_excel_bi_report.py     # Automated Excel BI & chart generator
├── run_pipeline.py                 # One-click end-to-end orchestrator
└── README.md
```

## How to Run
```bash
pip install xlsxwriter
python run_pipeline.py
```

---

## Author
**Edjeason Prado Bilan**  
BS Electronics Engineering | Master in Artificial Intelligence (Ongoing) | DataCamp Data Engineer Associate  
[LinkedIn](https://www.linkedin.com/in/edjeason/)
