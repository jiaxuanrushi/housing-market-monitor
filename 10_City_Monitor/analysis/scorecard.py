# -*- coding: utf-8 -*-
"""
analysis/scorecard.py
16 区「楼市健康度评分卡」：需求规模、需求动能、份额变化、土地热度、供应健康度、改善度 6 维度
（各维度用 16 区百分位打分 0—100），加权得到综合分并给出红黄绿灯。

输出：data/processed/city_scorecard.csv、output/charts/scorecard.png，并写入库表 scorecard。

用法：python analysis/scorecard.py
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
sys.path.insert(0, str(MODULE_DIR / "reporting"))
from common import load_sources, rel  # noqa: E402
import theme  # noqa: E402

PROC = MODULE_DIR / "data" / "processed"
CHARTS = MODULE_DIR / "output" / "charts"

WEIGHTS = {"size": 0.20, "momentum": 0.25, "share": 0.10, "land": 0.20, "supply": 0.15, "quality": 0.10}
GREEN_LINE = 62.0
RED_LINE = 42.0


def _pct_rank(s: pd.Series) -> pd.Series:
    return (s.rank(pct=True) * 100).round(1)


def main():
    cfg = load_sources()
    db = rel(cfg["paths"]["db"])
    conn = sqlite3.connect(db)
    latest = cfg["city"]["latest"]           # 2026-11
    year = latest[:4]
    months = [f"{year}-{m:02d}" for m in range(1, int(latest[5:7]) + 1)]
    prev_months = [f"{int(year) - 1}-{m:02d}" for m in range(1, int(latest[5:7]) + 1)]

    h = pd.read_sql("SELECT month, region_code, district, housing_units, housing_area FROM fact_housing_sales", conn)
    h["month"] = h["month"].astype(str)
    land = pd.read_sql("SELECT period, region_code, district, planned_gfa, transaction_price, premium_rate, is_residential FROM fact_land", conn)

    cur = h[h["month"].isin(months)]
    prv = h[h["month"].isin(prev_months)]

    rows = []
    for rc, g in h.groupby("region_code"):
        dist = g["district"].iloc[0]
        c = cur[cur["region_code"] == rc].sort_values("month")
        p = prv[prv["region_code"] == rc].sort_values("month")
        sales_cur = c["housing_area"].sum() / 1e4
        sales_prv = p["housing_area"].sum() / 1e4
        # 同口径同比：按「月份」对齐两年都有的月份（长江新区 2025-05 起单独统计，只比 5—11 月）
        cm = c["month"].str[5:7]
        pm = p["month"].str[5:7]
        common = sorted(set(cm) & set(pm))
        if len(common) >= 6:
            cu = c.loc[cm.isin(common), "housing_area"].sum()
            pu = p.loc[pm.isin(common), "housing_area"].sum()
            yoy = (cu / pu - 1) * 100 if pu > 0 else np.nan
        else:
            yoy = np.nan
        units_cur = c["housing_units"].sum()
        avg_cur = c["housing_area"].sum() / units_cur if units_cur else np.nan
        avg_prv = p["housing_area"].sum() / p["housing_units"].sum() if p["housing_units"].sum() else np.nan
        rows.append({
            "district": dist, "region_code": rc,
            "sales_2026_wm": sales_cur, "sales_2025_wm": sales_prv,
            "yoy_2026_pct": yoy, "yoy_months": len(common),
            "avg_area_2026": avg_cur, "avg_area_2025": avg_prv,
            "units_2026": units_cur,
        })
    sc = pd.DataFrame(rows)

    # 份额（全市 2026 1—11 月与 2025 同期）
    sc["share_2026_pct"] = (sc["sales_2026_wm"] / sc["sales_2026_wm"].sum() * 100).round(2)
    sc["share_2025_pct"] = (sc["sales_2025_wm"] / sc["sales_2025_wm"].sum() * 100).round(2)
    sc["share_chg_pp"] = (sc["share_2026_pct"] - sc["share_2025_pct"]).round(2)
    sc["avg_area_chg_pct"] = ((sc["avg_area_2026"] / sc["avg_area_2025"] - 1) * 100).round(1)

    # 土地（含住宅用地）：2026 1—11 与 2025-01~2026-11 累计
    land["premium_flag"] = (pd.to_numeric(land["premium_rate"], errors="coerce") > 0).astype(int)
    land["gfa_valid"] = pd.to_numeric(land["planned_gfa"], errors="coerce") > 0
    l26 = land[land["period"].isin(months)]
    l2y = land[land["period"] >= f"{int(year) - 1}-01"]
    la = l26.groupby("region_code").agg(land_amount_2026=("transaction_price", "sum"), land_count_2026=("transaction_price", "size"))
    la["land_amount_2026"] = (la["land_amount_2026"] / 1e4).round(2)
    lg = l26[l26["gfa_valid"]].groupby("region_code").apply(
        lambda d: d["transaction_price"].sum() * 1e4 / d["planned_gfa"].sum(), include_groups=False)
    la["land_floor_2026"] = lg.round(0)
    la["land_gfa_2026"] = (l26.groupby("region_code")["planned_gfa"].sum() / 1e4).round(2)
    l2a = l2y.groupby("region_code").agg(land_amount_2526=("transaction_price", "sum"), land_cnt_2526=("transaction_price", "size"),
                                         premium_cnt=("premium_flag", "sum"), land_gfa_2526=("planned_gfa", "sum"))
    l2a["land_amount_2526"] = (l2a["land_amount_2526"] / 1e4).round(2)
    l2a["premium_share_2526"] = (l2a["premium_cnt"] / l2a["land_cnt_2526"] * 100).round(1)
    l2a["land_gfa_2526"] = (l2a["land_gfa_2526"] / 1e4).round(2)
    sc = sc.merge(la, on="region_code", how="left").merge(
        l2a[["land_amount_2526", "premium_share_2526", "land_gfa_2526"]], on="region_code", how="left")
    for c in ["land_amount_2026", "land_count_2026", "land_floor_2026", "land_gfa_2026",
              "land_amount_2526", "premium_share_2526", "land_gfa_2526"]:
        sc[c] = sc[c].fillna(0)
    sc["pipeline_ratio"] = (sc["land_gfa_2526"] / sc["sales_2026_wm"]).round(2)

    # ---------- 打分（百分位） ----------
    sc["score_size"] = _pct_rank(sc["sales_2026_wm"])
    sc["score_momentum"] = _pct_rank(sc["yoy_2026_pct"].fillna(sc["yoy_2026_pct"].min()))
    sc["score_share"] = _pct_rank(sc["share_chg_pp"])
    sc["score_land"] = (0.5 * _pct_rank(sc["land_amount_2526"]) + 0.5 * _pct_rank(sc["land_floor_2026"])).round(1)
    sc["score_supply"] = _pct_rank(-sc["pipeline_ratio"])          # 潜在供应比越低越好
    sc["score_quality"] = _pct_rank(sc["avg_area_2026"])
    sc["score_total"] = (
        WEIGHTS["size"] * sc["score_size"] + WEIGHTS["momentum"] * sc["score_momentum"]
        + WEIGHTS["share"] * sc["score_share"] + WEIGHTS["land"] * sc["score_land"]
        + WEIGHTS["supply"] * sc["score_supply"] + WEIGHTS["quality"] * sc["score_quality"]
    ).round(1)
    sc["rating"] = np.where(sc["score_total"] >= GREEN_LINE, "绿灯",
                            np.where(sc["score_total"] >= RED_LINE, "黄灯", "红灯"))
    sc = sc.sort_values("score_total", ascending=False).reset_index(drop=True)
    sc.insert(0, "rank", range(1, len(sc) + 1))
    sc.to_csv(PROC / "city_scorecard.csv", index=False, encoding="utf-8-sig")
    sc.to_sql("scorecard", conn, if_exists="replace", index=False)
    conn.close()

    # ---------- 图：评分卡 ----------
    d = sc.sort_values("score_total")
    colors = {"绿灯": theme.GREEN, "黄灯": theme.GOLD, "红灯": theme.RED}
    fig, ax = plt.subplots(figsize=(10.5, 6.8))
    y = np.arange(len(d))
    ax.barh(y, d["score_total"], color=[colors[x] for x in d["rating"]], height=0.66)
    for i, (_, r) in enumerate(d.iterrows()):
        ax.text(r["score_total"] + 0.8, i, f"{r['score_total']:.1f}  {r['rating']}", va="center", fontsize=8.5,
                color="#333333")
    ax.set_yticks(y)
    ax.set_yticklabels(d["district"], fontsize=9)
    ax.set_xlim(0, 100)
    ax.axvline(GREEN_LINE, color=theme.GREEN, ls="--", lw=1)
    ax.axvline(RED_LINE, color=theme.RED, ls="--", lw=1)
    ax.set_xlabel("综合得分（0—100，16区百分位加权）")
    ax.set_title("武汉16区楼市健康度评分卡：光谷领跑、核心区与近郊分化（截至2026年11月）", fontsize=12, fontweight="bold", loc="left")
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(facecolor=theme.GREEN, label=f"绿灯 ≥{GREEN_LINE:.0f}"),
                       Patch(facecolor=theme.GOLD, label=f"黄灯 {RED_LINE:.0f}—{GREEN_LINE:.0f}"),
                       Patch(facecolor=theme.RED, label=f"红灯 <{RED_LINE:.0f}")], loc="lower right", frameon=False)
    plt.rcParams["axes.grid"] = True
    theme.save(fig, CHARTS / "scorecard.png")
    print(sc[["rank", "district", "sales_2026_wm", "yoy_2026_pct", "share_2026_pct", "share_chg_pp",
              "land_amount_2026", "land_floor_2026", "pipeline_ratio", "score_total", "rating"]].round(1).to_string())


if __name__ == "__main__":
    main()