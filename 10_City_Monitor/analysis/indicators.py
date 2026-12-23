# -*- coding: utf-8 -*-
"""
analysis/indicators.py
指标层：从数仓计算「全市月度指标」与「分区月度指标」，输出 CSV 并写入指标长表 fact_metrics。
口径见 config/indicators.yaml。

用法：python analysis/indicators.py
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

import numpy as np
import pandas as pd

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
from common import load_sources, rel  # noqa: E402

PROC = MODULE_DIR / "data" / "processed"


def _pct(s: pd.Series) -> pd.Series:
    return (s * 100).round(2)


def build_city_monthly(conn: sqlite3.Connection) -> pd.DataFrame:
    c = pd.read_sql("SELECT * FROM fact_city_sales ORDER BY month", conn)
    c["month"] = c["month"].astype(str)
    d = c[["month", "housing_units", "housing_area", "total_units", "total_area", "avg_area"]].copy()
    d["housing_area_wm"] = (d["housing_area"] / 1e4).round(2)
    d["housing_area_yoy"] = _pct(d["housing_area"].pct_change(12))
    d["housing_area_mom"] = _pct(d["housing_area"].pct_change())
    d["housing_area_ma3"] = (d["housing_area"].rolling(3).mean() / 1e4).round(2)
    # 年内累计同比：当年 1—当月累计 vs 上年同期（与全国“1—N月”口径一致）
    d = d.sort_values("month").reset_index(drop=True)
    d["_cum"] = d.groupby(d["month"].str[:4])["housing_area"].cumsum()
    d["housing_area_ytd_yoy"] = _pct(d["_cum"] / d["_cum"].shift(12) - 1)
    d = d.drop(columns="_cum")
    d["housing_share_of_total"] = (d["housing_area"] / d["total_area"] * 100).round(2)

    # 土地（含住宅用地）
    land = pd.read_sql("SELECT * FROM fact_land WHERE is_residential = 1", conn)
    land = land[land["period"].notna()].copy()
    land["premium_flag"] = (pd.to_numeric(land["premium_rate"], errors="coerce") > 0).astype(int)
    land["gfa_valid"] = pd.to_numeric(land["planned_gfa"], errors="coerce").notna() & (pd.to_numeric(land["planned_gfa"], errors="coerce") > 0)
    g = land.groupby("period")
    lm = pd.DataFrame({
        "land_res_count": g.size(),
        "land_res_gfa_wm": (g["planned_gfa"].sum() / 1e4).round(2),
        "land_res_amount_yi": (g["transaction_price"].sum() / 1e4).round(2),
        "land_premium_count": g["premium_flag"].sum(),
        "land_gfa_valid_count": g["gfa_valid"].sum(),
    })
    # 加权楼面价 = Σ成交价(万元)×10000 ÷ Σ规划建面(㎡)，仅在「有规划建面」的地块子集上计算（补录地块可能缺建面）
    lv = land[land["gfa_valid"]]
    gl = lv.groupby("period")
    lm["land_res_avg_floor"] = (gl["transaction_price"].sum() * 1e4 / gl["planned_gfa"].sum()).round(0)
    lm["land_premium_share"] = (lm["land_premium_count"] / lm["land_res_count"] * 100).round(1)
    prem = land[land["premium_flag"] == 1].groupby("period")["premium_rate"].mean().round(2)
    lm["land_premium_avg"] = prem
    lm = lm.reset_index().rename(columns={"period": "month"})

    full = pd.DataFrame({"month": pd.period_range(d["month"].min(), d["month"].max(), freq="M").astype(str)})
    d = full.merge(d, on="month", how="left").merge(lm, on="month", how="left")
    # 土地数据从 land_min 月起才有覆盖：此前月份保持 NaN（不能当 0），此后无成交的月份才是 0
    land_min = lm["month"].min() if len(lm) else "9999-99"
    after = d["month"] >= land_min
    for col in ["land_res_count", "land_res_gfa_wm", "land_res_amount_yi", "land_premium_count", "land_gfa_valid_count"]:
        d.loc[after, col] = d.loc[after, col].fillna(0)
    d["land_gfa_coverage_pct"] = np.where(d["land_res_count"] > 0,
                                           (d["land_gfa_valid_count"] / d["land_res_count"] * 100).round(1), np.nan)
    d["land_gfa_12m_wm"] = d["land_res_gfa_wm"].rolling(12, min_periods=12).sum().round(1)
    d["land_amount_12m_yi"] = d["land_res_amount_yi"].rolling(12, min_periods=12).sum().round(1)
    d["housing_area_12m_wm"] = (d["housing_area"].rolling(12, min_periods=12).sum() / 1e4).round(1)
    d["supply_pipeline_ratio"] = (d["land_gfa_12m_wm"] / d["housing_area_12m_wm"]).round(2)

    # 价格指数（70 城·武汉）
    p = pd.read_sql("SELECT period, new_mom, new_yoy, second_mom, second_yoy FROM fact_price_index", conn)
    p = p.rename(columns={"period": "month", "new_mom": "new_price_mom", "new_yoy": "new_price_yoy",
                          "second_mom": "second_price_mom", "second_yoy": "second_price_yoy"})
    d = d.merge(p, on="month", how="left")

    # 全国 + LPR
    n = pd.read_sql("SELECT period, sales_area_yoy, invest_yoy, new_start_yoy FROM fact_macro_national", conn)
    n = n.rename(columns={"period": "month", "sales_area_yoy": "national_sales_yoy",
                          "invest_yoy": "national_invest_yoy", "new_start_yoy": "national_new_start_yoy"})
    d = d.merge(n, on="month", how="left")
    l = pd.read_sql("SELECT period, lpr_1y, lpr_5y FROM fact_lpr", conn).rename(columns={"period": "month"})
    d = d.merge(l, on="month", how="left")

    # 全国 1 月无单独发布（1—2 月合并）：1 月值沿用 2 月发布值并在 flags 标注
    d["flag_national_jan_na"] = d["national_sales_yoy"].isna() & d["month"].str.endswith("-01")
    return d.sort_values("month").reset_index(drop=True)


def build_district_monthly(conn: sqlite3.Connection) -> pd.DataFrame:
    h = pd.read_sql("SELECT * FROM fact_housing_sales ORDER BY month", conn)
    h["month"] = h["month"].astype(str)
    h = h.sort_values(["region_code", "month"]).reset_index(drop=True)
    g = h.groupby("region_code")
    h["housing_area_yoy"] = g["housing_area"].apply(lambda s: _pct(s.pct_change(12))).reset_index(level=0, drop=True)
    h["housing_area_mom"] = g["housing_area"].apply(lambda s: _pct(s.pct_change())).reset_index(level=0, drop=True)
    tot = pd.read_sql("SELECT month, housing_area, housing_units FROM fact_city_sales", conn)
    h = h.merge(tot, on="month", how="left", suffixes=("", "_city"))
    h["share_pct"] = (h["housing_area"] / h["housing_area_city"] * 100).round(2)
    h["avg_area"] = (h["housing_area"] / h["housing_units"]).round(1)
    return h[["month", "district", "region_code", "housing_units", "housing_area", "avg_area",
              "share_pct", "housing_area_yoy", "housing_area_mom"]]


def to_fact_metrics(city: pd.DataFrame, dist: pd.DataFrame) -> pd.DataFrame:
    rows = []

    def put(period, region, metric, value, unit, source):
        if pd.isna(value):
            return
        rows.append({"period": period, "region_code": region, "metric": metric,
                     "value": float(value), "unit": unit, "source_id": source})

    # 全市
    city_map = [
        ("city_housing_area_wm", "housing_area_wm", "万㎡", "housing_monthly"),
        ("city_housing_units", "housing_units", "套", "housing_monthly"),
        ("city_housing_area_yoy", "housing_area_yoy", "%", "housing_monthly"),
        ("city_housing_area_ytd_yoy", "housing_area_ytd_yoy", "%", "housing_monthly"),
        ("city_housing_area_mom", "housing_area_mom", "%", "housing_monthly"),
        ("city_housing_area_ma3", "housing_area_ma3", "万㎡", "housing_monthly"),
        ("city_avg_area", "avg_area", "㎡", "housing_monthly"),
        ("city_housing_share_of_total", "housing_share_of_total", "%", "housing_monthly"),
        ("city_land_res_count", "land_res_count", "宗", "land_transactions"),
        ("city_land_res_gfa_wm", "land_res_gfa_wm", "万㎡", "land_transactions"),
        ("city_land_res_amount_yi", "land_res_amount_yi", "亿元", "land_transactions"),
        ("city_land_res_avg_floor", "land_res_avg_floor", "元/㎡", "land_transactions"),
        ("city_land_premium_count", "land_premium_count", "宗", "land_transactions"),
        ("city_land_premium_share", "land_premium_share", "%", "land_transactions"),
        ("city_land_premium_avg", "land_premium_avg", "%", "land_transactions"),
        ("city_land_gfa_coverage", "land_gfa_coverage_pct", "%", "land_transactions"),
        ("city_land_gfa_12m_wm", "land_gfa_12m_wm", "万㎡", "land_transactions"),
        ("city_land_amount_12m_yi", "land_amount_12m_yi", "亿元", "land_transactions"),
        ("city_supply_pipeline_ratio", "supply_pipeline_ratio", "倍", "land_transactions"),
        ("city_new_price_mom", "new_price_mom", "上月=100", "nbs_70city"),
        ("city_new_price_yoy", "new_price_yoy", "上年同月=100", "nbs_70city"),
        ("city_second_price_mom", "second_price_mom", "上月=100", "nbs_70city"),
        ("city_second_price_yoy", "second_price_yoy", "上年同月=100", "nbs_70city"),
        ("national_sales_area_yoy", "national_sales_yoy", "%", "nbs_national"),
        ("national_invest_yoy", "national_invest_yoy", "%", "nbs_national"),
        ("national_new_start_yoy", "national_new_start_yoy", "%", "nbs_national"),
        ("city_lpr_5y", "lpr_5y", "%", "lpr"),
        ("city_lpr_1y", "lpr_1y", "%", "lpr"),
    ]
    for metric, col, unit, src in city_map:
        if col in city.columns:
            for _, r in city.iterrows():
                if pd.notna(r[col]):
                    put(r["month"], "WH", metric, r[col], unit, src)
    # 分区
    dist_map = [
        ("district_housing_area_wm", lambda df: (df["housing_area"] / 1e4).round(3), "万㎡", "housing_monthly"),
        ("district_housing_units", lambda df: df["housing_units"], "套", "housing_monthly"),
        ("district_share_pct", lambda df: df["share_pct"], "%", "housing_monthly"),
        ("district_area_yoy", lambda df: df["housing_area_yoy"], "%", "housing_monthly"),
        ("district_area_mom", lambda df: df["housing_area_mom"], "%", "housing_monthly"),
        ("district_avg_area", lambda df: df["avg_area"], "㎡", "housing_monthly"),
    ]
    for metric, fn, unit, src in dist_map:
        vals = fn(dist)
        for p, rc, v in zip(dist["month"], dist["region_code"], vals):
            if pd.notna(v):
                rows.append({"period": p, "region_code": rc, "metric": metric, "value": float(v),
                             "unit": unit, "source_id": src})
    fm = pd.DataFrame(rows).dropna(subset=["period"])
    fm = fm[["period", "region_code", "metric", "value", "unit", "source_id"]].drop_duplicates(
        subset=["period", "region_code", "metric"], keep="last")
    return fm


def main():
    cfg = load_sources()
    conn = sqlite3.connect(rel(cfg["paths"]["db"]))
    city = build_city_monthly(conn)
    dist = build_district_monthly(conn)
    city.to_csv(PROC / "city_monthly_indicators.csv", index=False, encoding="utf-8-sig")
    dist.to_csv(PROC / "district_monthly_indicators.csv", index=False, encoding="utf-8-sig")

    fm = to_fact_metrics(city, dist)
    conn.execute("DELETE FROM fact_metrics")
    fm.to_sql("fact_metrics", conn, if_exists="append", index=False)
    conn.commit()
    conn.close()
    print(f"city_monthly_indicators: {city.shape}; district_monthly_indicators: {dist.shape}; fact_metrics: {fm.shape}")
    print(city[["month", "housing_area_wm", "housing_area_yoy", "housing_area_ma3", "land_res_amount_yi",
                "supply_pipeline_ratio", "new_price_yoy", "national_sales_yoy", "lpr_5y"]].tail(6).to_string())


if __name__ == "__main__":
    main()