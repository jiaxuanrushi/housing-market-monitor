# -*- coding: utf-8 -*-
"""
warehouse/build_warehouse.py
把「住宅月度成交 + 土地成交 + 宏观（70城/全国/LPR/年度公报）+ 政策事件」统一装进
一个 SQLite 数仓（data/wuhan_market.db）：维度表 + 事实宽表 + 指标长表 fact_metrics + 应用视图。

用法：python warehouse/build_warehouse.py [--config config/sources.yaml]
"""
from __future__ import annotations

import argparse
import json
import sqlite3
import sys
from pathlib import Path

import pandas as pd
import yaml

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
from common import load_sources, rel  # noqa: E402

SCHEMA = MODULE_DIR / "warehouse" / "schema.sql"
PROC = MODULE_DIR / "data" / "processed"


def _region_lookup(dim_region: pd.DataFrame) -> dict:
    m = {}
    for _, r in dim_region.iterrows():
        m[str(r["region_name"]).strip()] = r["region_code"]
        for a in str(r.get("aliases") or "").split("|"):
            if a.strip():
                m[a.strip()] = r["region_code"]
    return m


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default=None)
    args = ap.parse_args()
    cfg = load_sources(args.config)
    db = rel(cfg["paths"]["db"])
    db.parent.mkdir(parents=True, exist_ok=True)
    if db.exists():
        db.unlink()
    conn = sqlite3.connect(db)

    # ---------------- 建 schema ----------------
    conn.executescript(SCHEMA.read_text(encoding="utf-8"))

    # ---------------- 维度：区域 ----------------
    dim_region = pd.read_csv(MODULE_DIR / "config" / "dim_region.csv", dtype=str)
    dim_region.to_sql("dim_region", conn, if_exists="append", index=False)
    rmap = _region_lookup(dim_region)

    # ---------------- 维度：数据源 ----------------
    src_rows = []
    for k, v in cfg["sources"].items():
        url = v.get("column_url") or v.get("list_url") or v.get("csv") or ""
        src_rows.append({"source_id": k, "dataset": k, "name": v.get("name", k), "url": str(url)})
    pd.DataFrame(src_rows).to_sql("dim_source", conn, if_exists="append", index=False)

    # ---------------- 维度：指标 ----------------
    ind = yaml.safe_load((MODULE_DIR / "config" / "indicators.yaml").read_text(encoding="utf-8"))
    dim_metric = pd.DataFrame(ind["metrics"])[["metric", "name_cn", "unit", "category", "description"]]
    dim_metric.to_sql("dim_metric", conn, if_exists="append", index=False)

    # ---------------- 事实：住宅月度成交（分区 + 全市） ----------------
    h = pd.read_csv(rel(cfg["sources"]["housing_monthly"]["csv"]), dtype={"month": str})
    h["region_code"] = h["district"].map(rmap)
    miss = h.loc[h["region_code"].isna(), "district"].unique()
    if len(miss):
        print("[WARN] 未匹配到 region_code 的区县:", miss)
    h["avg_area"] = (h["housing_area"] / h["housing_units"]).round(2)
    h[["month", "district", "region_code", "housing_units", "housing_area",
       "total_units", "total_area", "avg_area", "source_url", "publish_date"]].to_sql(
        "fact_housing_sales", conn, if_exists="replace", index=False)

    c = pd.read_csv(rel(cfg["sources"]["housing_monthly"]["total_csv"]), dtype={"month": str})
    c["avg_area"] = (c["housing_area"] / c["housing_units"]).round(2)
    c[["month", "housing_units", "housing_area", "total_units", "total_area", "avg_area",
       "source_url", "publish_date"]].to_sql("fact_city_sales", conn, if_exists="replace", index=False)

    # ---------------- 事实：土地成交 ----------------
    land = pd.read_csv(rel(cfg["sources"]["land_transactions"]["csv"]), dtype={"land_id": str})
    land["transaction_date"] = pd.to_datetime(land["transaction_date"], errors="coerce")
    land["period"] = land["transaction_date"].dt.strftime("%Y-%m")
    land["region_code"] = land["district"].map(rmap)
    land_cols = ["land_id", "transaction_date", "period", "district", "region_code", "location",
                 "land_use", "land_use_category", "is_residential", "land_area", "planned_gfa", "far",
                 "starting_price", "transaction_price", "floor_price", "premium_rate", "developer",
                 "developer_group", "bidder_count", "bidding_rounds", "announcement", "source_type",
                 "source_url", "publish_date", "notes", "gfa_note"]
    land["transaction_date"] = land["transaction_date"].dt.strftime("%Y-%m-%d")
    land[land_cols].to_sql("fact_land", conn, if_exists="replace", index=False)

    # ---------------- 事实：宏观 ----------------
    p70 = pd.read_csv(PROC / cfg["sources"]["nbs_70city"]["parsed_csv"])
    p70.to_sql("fact_price_index", conn, if_exists="replace", index=False)

    nat = pd.read_csv(PROC / cfg["sources"]["nbs_national"]["parsed_csv"])
    nat.to_sql("fact_macro_national", conn, if_exists="replace", index=False)

    lpr = pd.read_csv(PROC / cfg["sources"]["lpr"]["parsed_csv"])
    lpr.to_sql("fact_lpr", conn, if_exists="replace", index=False)

    ann = pd.read_csv(PROC / cfg["sources"]["wuhan_annual"]["parsed_csv"])
    ann.to_sql("fact_wuhan_annual", conn, if_exists="replace", index=False)

    ev = pd.read_csv(rel(cfg["sources"]["policy_events"]["csv"]), dtype=str)
    ev.insert(0, "event_id", range(1, len(ev) + 1))
    ev.to_sql("fact_events", conn, if_exists="replace", index=False)

    # ---------------- 采集日志 ----------------
    log_path = MODULE_DIR / "data" / "raw" / "collect_log.jsonl"
    if log_path.exists():
        seen = {}
        for line in log_path.read_text(encoding="utf-8").splitlines():
            if not line.strip():
                continue
            e = json.loads(line)
            seen[(e.get("dataset"), e.get("period"), e.get("url"), e.get("status"))] = e
        log_df = pd.DataFrame(list(seen.values()))
        log_df = log_df.rename(columns={"url": "url"})[["dataset", "period", "url", "status", "rows", "note", "fetched_at"]]
        log_df.to_sql("data_source_log", conn, if_exists="append", index=False)

    conn.commit()
    # ---------------- 汇总 ----------------
    tabs = ["dim_region", "dim_metric", "dim_source", "fact_housing_sales", "fact_city_sales", "fact_land",
            "fact_price_index", "fact_macro_national", "fact_lpr", "fact_wuhan_annual", "fact_events",
            "fact_metrics", "data_source_log"]
    print(f"DB built: {db}")
    for t in tabs:
        n = conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
        print(f"  {t:<22} {n:>6} rows")
    conn.close()


if __name__ == "__main__":
    main()