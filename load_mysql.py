"""Load a Vendor Transactions CSV into MySQL (`vendor_db`).

Never hardcodes, prints, or saves your MySQL password — prompts via getpass
if MYSQL_PASSWORD is not set in the environment.

Usage:
    python load_mysql.py path/to/your_file.csv
"""
from __future__ import annotations

import getpass
import os
import sys
from pathlib import Path
from urllib.parse import quote_plus

import pandas as pd
from sqlalchemy import create_engine, text

REQUIRED_COLUMNS = [
    "vendor_name",
    "promised_date",
    "receipt_date",
    "ordered_qty",
    "received_qty",
    "po_unit_price",
    "invoice_unit_price",
    "invoice_amount",
]
OPTIONAL_COLUMNS = [
    "defect_qty",
    "quality_issue_count",
    "issue_date",
    "resolved_date",
]


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: python load_mysql.py path/to/transactions.csv")
        return 1
    csv_path = Path(sys.argv[1])
    if not csv_path.is_file():
        print(f"[ERROR] CSV not found: {csv_path}")
        return 1

    host = os.getenv("MYSQL_HOST", "localhost")
    port = os.getenv("MYSQL_PORT", "3306")
    user = os.getenv("MYSQL_USER", "root")
    db_name = os.getenv("MYSQL_DATABASE", "vendor_db")
    password = os.getenv("MYSQL_PASSWORD")
    if password is None:
        password = getpass.getpass(f"MySQL password for {user}@{host}:{port} (press Enter for blank XAMPP password): ")

    df = pd.read_csv(csv_path, encoding="utf-8-sig")
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        print(f"[ERROR] Missing required columns: {', '.join(missing)}")
        return 1

    keep = REQUIRED_COLUMNS + [c for c in OPTIONAL_COLUMNS if c in df.columns]
    clean = df[keep].copy()
    clean["vendor_name"] = clean["vendor_name"].astype(str).str.strip()
    for c in ["promised_date", "receipt_date", "issue_date", "resolved_date"]:
        if c in clean.columns:
            clean[c] = pd.to_datetime(clean[c], errors="coerce").dt.date
    for c in ["ordered_qty", "received_qty", "po_unit_price", "invoice_unit_price", "invoice_amount", "defect_qty", "quality_issue_count"]:
        if c in clean.columns:
            clean[c] = pd.to_numeric(clean[c], errors="coerce")

    pwd = quote_plus(password)
    root_engine = create_engine(f"mysql+pymysql://{user}:{pwd}@{host}:{port}?charset=utf8mb4", connect_args={"connect_timeout": 5})
    with root_engine.begin() as conn:
        conn.execute(text(f"CREATE DATABASE IF NOT EXISTS `{db_name}`"))

    db_engine = create_engine(f"mysql+pymysql://{user}:{pwd}@{host}:{port}/{db_name}?charset=utf8mb4", connect_args={"connect_timeout": 5})
    with db_engine.begin() as conn:
        conn.execute(
            text(
                """
                CREATE TABLE IF NOT EXISTS vendor_transactions (
                    id BIGINT AUTO_INCREMENT PRIMARY KEY,
                    vendor_name VARCHAR(255) NOT NULL,
                    promised_date DATE,
                    receipt_date DATE,
                    ordered_qty DECIMAL(14,2),
                    received_qty DECIMAL(14,2),
                    po_unit_price DECIMAL(14,4),
                    invoice_unit_price DECIMAL(14,4),
                    invoice_amount DECIMAL(16,2),
                    defect_qty DECIMAL(14,2) NULL,
                    quality_issue_count INT NULL,
                    issue_date DATE NULL,
                    resolved_date DATE NULL,
                    INDEX idx_vt_vendor (vendor_name),
                    INDEX idx_vt_receipt_date (receipt_date)
                )
                """
            )
        )
        conn.execute(
            text(
                """
                CREATE OR REPLACE VIEW vendor_performance AS
                SELECT
                    vendor_name,
                    COUNT(*) AS line_count,
                    ROUND(SUM(invoice_amount), 2) AS invoice_amount,
                    ROUND(100 * AVG(CASE WHEN receipt_date <= promised_date THEN 1 ELSE 0 END), 2) AS otd_pct,
                    ROUND(100 * SUM(received_qty) / NULLIF(SUM(ordered_qty), 0), 2) AS fill_rate_pct,
                    ROUND(100 * SUM((invoice_unit_price - po_unit_price) * received_qty)
                        / NULLIF(SUM(po_unit_price * received_qty), 0), 2) AS price_variance_pct,
                    ROUND(SUM(GREATEST(0, (invoice_unit_price - po_unit_price) * received_qty)), 2) AS overcharge,
                    CASE
                        WHEN 100 * AVG(CASE WHEN receipt_date <= promised_date THEN 1 ELSE 0 END) >= 95 THEN 'A'
                        WHEN 100 * AVG(CASE WHEN receipt_date <= promised_date THEN 1 ELSE 0 END) >= 85 THEN 'B'
                        WHEN 100 * AVG(CASE WHEN receipt_date <= promised_date THEN 1 ELSE 0 END) >= 75 THEN 'C'
                        ELSE 'D'
                    END AS delivery_grade
                FROM vendor_transactions
                GROUP BY vendor_name
                """
            )
        )
        conn.execute(text("DELETE FROM vendor_transactions"))
        clean.to_sql("vendor_transactions", conn, if_exists="append", index=False, chunksize=5000)
        row_count = int(conn.execute(text("SELECT COUNT(*) FROM vendor_transactions")).scalar() or 0)
        vendor_count = int(conn.execute(text("SELECT COUNT(*) FROM vendor_performance")).scalar() or 0)

    print(f"SUCCESS: Loaded {row_count:,} rows into `{db_name}.vendor_transactions` ({vendor_count} vendors in `vendor_performance` view).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
