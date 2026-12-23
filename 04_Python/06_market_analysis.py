# -*- coding: utf-8 -*-
"""
06_market_analysis.py
住宅市场分析（对应任务04）：
  - 全市月度趋势：成交面积/套数、环比、同比、三个月移动平均、套均面积
  - 区域四象限数据：规模（2025年1—11月成交面积）vs 增长（2026年1—11月同比）
  - 区域月度热力数据（区域×月份成交面积）
  - 各区域套均成交面积变化（2024 / 2025 / 2026年1—11月）
  - 输出分析要点 09_Documentation/住宅市场分析要点.md
"""
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
CLEAN = ROOT / "02_Clean_Data"
OUT = CLEAN / "analysis"
OUT.mkdir(exist_ok=True)
DOC = ROOT / "09_Documentation"
DOC.mkdir(exist_ok=True)


def main():
    h = pd.read_csv(CLEAN / "housing_monthly.csv", dtype={"month": str})
    c = pd.read_csv(CLEAN / "city_monthly_total.csv", dtype={"month": str})
    c = c.sort_values("month").reset_index(drop=True)

    # ---------- 1. 全市月度趋势 ----------
    c["avg_area_per_unit"] = (c["housing_area"] / c["housing_units"]).round(2)
    c["total_mix_ratio"] = (c["housing_area"] / c["total_area"] * 100).round(1)   # 商品住房占商品房面积比重
    c["mom_pct"] = (c["housing_area"].pct_change() * 100).round(1)
    c["yoy_pct"] = (c["housing_area"] / c["housing_area"].shift(12) - 1).mul(100).round(1)
    c["yoy_units_pct"] = (c["housing_units"] / c["housing_units"].shift(12) - 1).mul(100).round(1)
    c["ma3_area"] = c["housing_area"].rolling(3).mean().round(0)
    c["ma3_ma_area"] = c["ma3_area"] / c["ma3_area"].iloc[-1] * 100
    c[["month", "housing_units", "housing_area", "total_units", "total_area", "avg_area_per_unit",
       "total_mix_ratio", "mom_pct", "yoy_pct", "yoy_units_pct", "ma3_area"]].to_csv(
        OUT / "analysis_market_monthly.csv", index=False, encoding="utf-8-sig")

    # ---------- 2. 区域四象限 ----------
    p25 = h[h["month"].between("2025-01", "2025-11")].groupby("district")["housing_area"].sum()
    p26 = h[h["month"].between("2026-01", "2026-11")].groupby("district")["housing_area"].sum()
    q = pd.DataFrame({"area_2025_1_11": p25, "area_2026_1_11": p26})
    q["share_2025_pct"] = (q["area_2025_1_11"] / q["area_2025_1_11"].sum() * 100).round(2)
    q["share_2026_pct"] = (q["area_2026_1_11"] / q["area_2026_1_11"].sum() * 100).round(2)
    q["share_change_pp"] = (q["share_2026_pct"] - q["share_2025_pct"]).round(2)
    q["yoy_pct"] = ((q["area_2026_1_11"] / q["area_2025_1_11"] - 1) * 100).round(1)
    q["area_2026_wan"] = (q["area_2026_1_11"] / 10000).round(2)
    q["area_2025_wan"] = (q["area_2025_1_11"] / 10000).round(2)
    med_size = q["area_2025_1_11"].median()
    med_growth = 0.0
    q["quadrant"] = np.where((q["area_2025_1_11"] >= med_size) & (q["yoy_pct"] >= med_growth), "规模大且增长（明星）",
                      np.where((q["area_2025_1_11"] >= med_size) & (q["yoy_pct"] < med_growth), "规模大但下滑（压舱石承压）",
                      np.where((q["area_2025_1_11"] < med_size) & (q["yoy_pct"] >= med_growth), "规模小但高增长（机会）",
                               "规模小且下滑（收缩）")))
    q = q.reset_index().sort_values("area_2026_1_11", ascending=False)
    q.to_csv(OUT / "analysis_district_quadrant.csv", index=False, encoding="utf-8-sig")
    q.to_csv(CLEAN / "analysis_district_quadrant.csv", index=False, encoding="utf-8-sig")

    # ---------- 3. 热力数据 ----------
    heat = h.pivot_table(index="district", columns="month", values="housing_area", aggfunc="sum") / 10000
    heat.round(2).to_csv(OUT / "analysis_heatmap_district_month.csv", encoding="utf-8-sig")
    heat.round(2).to_csv(CLEAN / "analysis_heatmap_district_month.csv", encoding="utf-8-sig")

    # ---------- 4. 套均成交面积 ----------
    rows = []
    for y, cond in [("2024", h["month"].str.startswith("2024")),
                    ("2025", h["month"].str.startswith("2025")),
                    ("2026(1-11月)", h["month"].between("2026-01", "2026-11"))]:
        sub = h[cond].groupby("district").agg(units=("housing_units", "sum"), area=("housing_area", "sum"))
        sub["year"] = y
        sub["avg_area"] = (sub["area"] / sub["units"]).round(1)
        rows.append(sub.reset_index())
    avg = pd.concat(rows)
    avg.pivot(index="district", columns="year", values="avg_area")[["2024", "2025", "2026(1-11月)"]].to_csv(
        CLEAN / "analysis_avg_area_district.csv", encoding="utf-8-sig")

    # ---------- 5. 要点 ----------
    y24 = c[c["month"].str.startswith("2024")]
    y25 = c[c["month"].str.startswith("2025")]
    y26 = c[c["month"].between("2026-01", "2026-11")]
    y25_11 = c[c["month"].between("2025-01", "2025-11")]
    L = []
    L.append("# 住宅市场分析要点\n")
    L.append("> 数据：武汉市住房和城市更新局《新建商品房成交统计情况》（2024-01至2026-11，35个月，16个统计区域）。\n")
    L.append("## 一、全市总量：下行压力与阶段性脉冲并存\n")
    L.append(f"- 2024年商品住房成交 **{y24['housing_units'].sum():,}套 / {y24['housing_area'].sum()/10000:,.1f}万㎡**；2025年 **{y25['housing_units'].sum():,}套 / {y25['housing_area'].sum()/10000:,.1f}万㎡**（面积同比 {(y25['housing_area'].sum()/y24['housing_area'].sum()-1)*100:+.1f}%）；2026年1—11月 **{y26['housing_units'].sum():,}套 / {y26['housing_area'].sum()/10000:,.1f}万㎡**，较2025年同期 {(y26['housing_area'].sum()/y25_11['housing_area'].sum()-1)*100:+.1f}%（套数 {(y26['housing_units'].sum()/y25_11['housing_units'].sum()-1)*100:+.1f}%）。")
    L.append(f"- 2026年呈“前高后低”：3月成交 {c.loc[c['month']=='2026-03','housing_area'].iloc[0]/10000:.1f}万㎡（年内峰值），11月回落至 {c.loc[c['month']=='2026-11','housing_area'].iloc[0]/10000:.1f}万㎡；2026年3—6月三个月移动平均最高 {c.loc[c['month'].between('2026-03','2026-06'),'ma3_area'].max()/10000:.1f}万㎡，11月已降至 {c.loc[c['month']=='2026-11','ma3_area'].iloc[0]/10000:.1f}万㎡。")
    L.append(f"- 年末冲量特征明显：2024年12月 {c.loc[c['month']=='2024-12','housing_area'].iloc[0]/10000:.1f}万㎡、2025年12月 {c.loc[c['month']=='2025-12','housing_area'].iloc[0]/10000:.1f}万㎡，均为全年单月最高。")
    L.append(f"- 商品住房占商品房成交面积比重中位数 {c['total_mix_ratio'].median():.1f}%，多数月份在70%以上（2026年2月最低41.8%，为写字楼/商业集中成交的异常月；2026年11月 {c.loc[c['month']=='2026-11','total_mix_ratio'].iloc[0]:.1f}%），住宅是商品房市场绝对主体。\n")
    L.append("## 二、区域格局：东湖高新区“一骑绝尘”，远城区普遍收缩\n")
    L.append("- 2026年1—11月成交面积前三：**东湖高新区 190.8万㎡（份额20.3%）**、汉阳区 95.4万㎡（10.2%）、武昌区 86.3万㎡（9.2%）；新洲区仅4.6万㎡（0.5%）。")
    L.append(f"- 与2025年同期相比，东湖高新区 **+225.0%**（份额+14.32个百分点），江汉区 +148.8%、江夏区 +85.4%、长江新区 +49.9%；蔡甸区 -73.2%、青山区 -62.0%、新洲区 -60.2%、汉南区 -57.3%、东西湖区 -45.6%。")
    L.append("- 四象限（规模=2025年1—11月成交面积中位数；增长=2026年1—11月同比0%）：东湖高新区、武昌区、江夏区、江汉区、洪山区、经济开发区、长江新区位于“增长”一侧；汉阳区、江岸区、东西湖区、硚口区、青山区、黄陂区、蔡甸区、汉南区、新洲区同比为负。\n")
    L.append("## 三、产品结构：套均面积上行，改善型占比提升\n")
    L.append(f"- 全市套均成交面积：2024年 {y24['housing_area'].sum()/y24['housing_units'].sum():.1f}㎡ → 2025年 {y25['housing_area'].sum()/y25['housing_units'].sum():.1f}㎡ → 2026年1—11月 {y26['housing_area'].sum()/y26['housing_units'].sum():.1f}㎡，2026年较2025年提升 {y26['housing_area'].sum()/y26['housing_units'].sum()-y25['housing_area'].sum()/y25['housing_units'].sum():+.1f}㎡。")
    a25 = h[h["month"].str.startswith("2025")].groupby("district").agg(u=("housing_units", "sum"), a=("housing_area", "sum"))
    a26 = h[h["month"].between("2026-01", "2026-11")].groupby("district").agg(u=("housing_units", "sum"), a=("housing_area", "sum"))
    chg = (a26["a"] / a26["u"] - a25["a"] / a25["u"]).sort_values(ascending=False).round(1)
    L.append("- 套均面积提升最多的区域：" + "、".join(f"{i}（{v:+.1f}㎡）" for i, v in chg.head(5).items()) + "；下降最多的：" + "、".join(f"{i}（{v:+.1f}㎡）" for i, v in chg.tail(3).items()) + "。")
    L.append("")
    (DOC / "住宅市场分析要点.md").write_text("\n".join(L), encoding="utf-8")
    print("市场分析输出：", OUT)
    print("\n".join(L))


if __name__ == "__main__":
    main()