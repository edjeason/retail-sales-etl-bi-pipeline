"""
One-Click Pipeline Orchestrator
-------------------------------
Runs the complete end-to-end Retail Sales Analytics & Automation Pipeline:
  1. ETL: Clean & validate raw CSV -> load SQLite database + audit log
  2. BI : Execute SQL KPI queries -> generate Executive Excel BI Report
"""

import subprocess
import sys
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def main() -> None:
    steps = [
        ("Step 1/2: Running Python ETL & Data Quality Audit...", "01_etl_to_sqlite.py"),
        ("Step 2/2: Generating Executive Excel BI Report...", "03_build_excel_bi_report.py"),
    ]
    for label, script in steps:
        print(f"\n>>> {label}")
        res = subprocess.run([sys.executable, os.path.join(BASE_DIR, script)], check=True)
        if res.returncode != 0:
            sys.exit(res.returncode)
    print("\nPipeline completed successfully!")


if __name__ == "__main__":
    main()
