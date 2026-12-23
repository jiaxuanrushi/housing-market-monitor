# -*- coding: utf-8 -*-
"""
05_build_database.py
建立 SQLite 数据库 03_Database/wuhan_housing.db（housing_monthly / city_monthly_total / land_transactions），
并一键导出 Excel：02_Clean_Data/武汉住宅与土地成交数据_2024-2026.xlsx
"""
import sqlite3
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
CLEAN = ROOT / "02_Clean_Data"
DB_DIR = ROOT / "03_Database"
DB_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DB_DIR / "wuhan_housing.db"
XLSX_PATH = CLEAN / "武汉住宅与土地成交数据_2024-2026.xlsx"

NUM_COLS = ["housing_units", "housing_area", "office_units", "office_area", "commercial_units",
            "commercial_area", "other_units", "other_area", "total_units", "total_area"]


def load():
    h = pd.read_csv(CLEAN / "housing_monthly.csv", dtype={"month": str})
    c = pd.read_csv(CLEAN / "city_monthly_total.csv", dtype={"month": str})
    l = pd.read_csv(CLEAN / "land_transactions.csv", dtype={"land_id": str})
    return h, c, l


def build_sqlite(h, c, l):
    if DB_PATH.exists():
        DB_PATH.unlink()
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.executescript("""
    CREATE TABLE housing_monthly (
        month TEXT NOT NULL,
        district TEXT NOT NULL,
        housing_units INTEGER, housing_area REAL,
        office_units INTEGER, office_area REAL,
        commercial_units INTEGER, commercial_area REAL,
        other_units INTEGER, other_area REAL,
        total_units INTEGER, total_area REAL,
        source_url TEXT, publish_date TEXT,
        PRIMARY KEY (month, district)
    );
    CREATE TABLE city_monthly_total (
        month TEXT PRIMARY KEY,
        housing_units INTEGER, housing_area REAL,
        office_units INTEGER, office_area REAL,
        commercial_units INTEGER, commercial_area REAL,
        other_units INTEGER, other_area REAL,
        total_units INTEGER, total_area REAL,
        source_url TEXT, publish_date TEXT
    );
    CREATE TABLE land_transactions (
        land_id TEXT PRIMARY KEY,
        transaction_date TEXT,
        transaction_year TEXT, transaction_month TEXT,
        district TEXT, location TEXT,
        land_use TEXT, land_use_category TEXT, is_residential INTEGER,
        land_area REAL, planned_gfa REAL, far REAL,
        starting_price REAL, transaction_price REAL,
        floor_price REAL, premium_rate REAL,
        developer TEXT, developer_group TEXT,
        bidder_count INTEGER, bidding_rounds INTEGER,
        announcement TEXT, source_type TEXT, source_url TEXT, publish_date TEXT,
        notes TEXT, gfa_note TEXT
    );
    CREATE TABLE data_source_log (
        dataset TEXT, item TEXT, url TEXT, publish_date TEXT, note TEXT
    );
    """)
    h.to_sql("housing_monthly", conn, if_exists="append", index=False)
    c.to_sql("city_monthly_total", conn, if_exists="append", index=False)
    l.to_sql("land_transactions", conn, if_exists="append", index=False)

    # 来源日志
    logs = []
    sh = pd.read_csv(ROOT / "01_Raw_Data" / "sources_housing.csv")
    for _, r in sh.iterrows():
        logs.append(("housing_monthly", r["month"], r["url"], str(r["publish_date"]), r["page_title"]))
    sl = pd.read_csv(ROOT / "01_Raw_Data" / "sources_land.csv")
    for _, r in sl.iterrows():
        logs.append(("land_transactions", r["announcement"], r["url"], str(r["publish_date"])[:10], r["title"]))
    pd.DataFrame(logs, columns=["dataset", "item", "url", "publish_date", "note"]).to_sql(
        "data_source_log", conn, if_exists="append", index=False)

    # 索引与视图
    cur.executescript("""
    CREATE INDEX idx_housing_district ON housing_monthly(district, month);
    CREATE INDEX idx_land_district ON land_transactions(district, transaction_month);
    CREATE INDEX idx_land_date ON land_transactions(transaction_date);
    CREATE VIEW v_housing_market AS
    SELECT h.month, h.district, h.housing_units, h.housing_area,
           ROUND(h.housing_area / NULLIF(h.housing_units, 0), 2) AS avg_area_per_unit,
           ROUND(100.0 * h.housing_units / NULLIF(c.housing_units, 0), 2) AS market_share_pct
    FROM housing_monthly h JOIN city_monthly_total c ON h.month = c.month;
    CREATE VIEW v_land_residential AS
    SELECT * FROM land_transactions WHERE is_residential = 1;
    """)
    conn.commit()
    cur.execute("PRAGMA integrity_check")
    print("SQLite integrity_check:", cur.fetchone()[0])
    for t in ["housing_monthly", "city_monthly_total", "land_transactions", "data_source_log"]:
        n = cur.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
        print(f"  {t}: {n} 行")
    conn.close()


def export_excel(h, c, l):
    wb = Workbook()
    ws = wb.active
    ws.title = "00_说明"
    ws["A1"] = "武汉住宅市场与土地成交数据（2024-01 至 2026-11）"
    ws["A1"].font = Font(bold=True, size=14)
    notes = [
        "",
        "数据说明：",
        "1. housing_monthly：武汉市住房和城市更新局《新建商品房成交统计情况》月度页面，区域明细（2024-01至2026-11，544行）。",
        "2. city_monthly_total：同上，官方全市“合计”行（35行），用于核对与计算市场份额。",
        "3. land_transactions：武汉市自然资源和城乡建设局“成交结果—成交信息表”（2025年第1号—2026年第16号，310条）",
        "   + 中国土地市场网成交公示补录（2026-10-16、2026-11-13、2026-11-24三场，34条），共344条；is_residential=1 为含住宅用途地块。",
        "4. 官方月度成交表不含成交金额，不能据此计算住宅成交均价；套均成交面积=成交面积÷成交套数。",
        "5. 统计区域变化：2024-01至2025-04为15个区域；2025-05起新增“长江新区”，为16个区域。",
        "6. 详细字段口径见 09_Documentation/数据字典.md；来源清单见 01_Raw_Data/sources_*.csv 与数据库 data_source_log 表。",
    ]
    for i, t in enumerate(notes, start=2):
        ws.cell(row=i, column=1, value=t)
    ws.column_dimensions["A"].width = 120

    def write_sheet(name, df):
        s = wb.create_sheet(name)
        s.append(list(df.columns))
        for c_ in s[1]:
            c_.font = Font(bold=True, color="FFFFFF")
            c_.fill = PatternFill("solid", fgColor="1F4E78")
            c_.alignment = Alignment(horizontal="center", vertical="center")
        for row in df.itertuples(index=False):
            s.append([None if pd.isna(v) else (v.item() if hasattr(v, "item") else v) for v in row])
        s.freeze_panes = "A2"
        s.auto_filter.ref = s.dimensions
        for j, col in enumerate(df.columns, start=1):
            width = max(len(str(col)) * 2 + 2, 10)
            if df[col].dtype == object:
                width = min(max(width, int(df[col].astype(str).str.len().max() or 10) + 2), 60)
            s.column_dimensions[get_column_letter(j)].width = width
        return s

    s1 = write_sheet("housing_monthly", h)
    s2 = write_sheet("city_monthly_total", c)
    s3 = write_sheet("land_transactions", l)
    for s in (s1, s2, s3):
        for row in s.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
                elif isinstance(cell.value, int) and cell.column > 4:
                    cell.number_format = "#,##0"

    wb.save(XLSX_PATH)
    print("Excel 导出:", XLSX_PATH)


def main():
    h, c, l = load()
    build_sqlite(h, c, l)
    export_excel(h, c, l)


if __name__ == "__main__":
    main()