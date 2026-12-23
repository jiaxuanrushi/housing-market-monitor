# -*- coding: utf-8 -*-
"""
07_land_analysis.py
土地市场分析（对应任务02/04）：
  - 区域汇总：含住宅用地宗数、成交金额、规划建面、加权楼面价、溢价宗数
  - 月度土地—住宅对照（2025-01 至 2026-11）
  - 房企（集团）拿地排行
  - 溢价地块清单
  - 东湖高新区（光谷）住宅用地明细
  - 竞品表读取與整理
  - 输出 09_Documentation/土地市场分析要点.md
"""
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
CLEAN = ROOT / "02_Clean_Data"
OUT = CLEAN / "analysis"
OUT.mkdir(exist_ok=True)
DOC = ROOT / "09_Documentation"


def main():
    land = pd.read_csv(CLEAN / "land_transactions.csv", dtype={"land_id": str})
    land["transaction_date"] = pd.to_datetime(land["transaction_date"], errors="coerce")
    res = land[land["is_residential"] == 1].copy()
    h = pd.read_csv(CLEAN / "housing_monthly.csv", dtype={"month": str})
    c = pd.read_csv(CLEAN / "city_monthly_total.csv", dtype={"month": str})

    # ---------- 1. 区域汇总 ----------
    g = res.groupby("district").agg(
        parcels=("land_id", "size"),
        amount_wan=("transaction_price", "sum"),
        gfa=("planned_gfa", "sum"),
        land_area=("land_area", "sum"),
        premium_parcels=("premium_rate", lambda s: int((s > 0).sum())),
        max_premium=("premium_rate", "max"),
    ).reset_index()
    g["amount_yi"] = (g["amount_wan"] / 10000).round(2)
    g["gfa_wan"] = (g["gfa"] / 10000).round(1)
    g["wavg_floor_price"] = (g["amount_wan"] * 10000 / g["gfa"].replace(0, pd.NA)).round(0)
    g["premium_share_pct"] = (g["premium_parcels"] / g["parcels"] * 100).round(1)
    g = g.sort_values("amount_yi", ascending=False)
    g.to_csv(OUT / "analysis_land_district_summary.csv", index=False, encoding="utf-8-sig")
    g.to_csv(CLEAN / "analysis_land_district_summary.csv", index=False, encoding="utf-8-sig")

    # 分年度区域
    res["year"] = res["transaction_date"].dt.year
    gy = res.groupby(["district", "year"]).agg(amount_wan=("transaction_price", "sum"), parcels=("land_id", "size")).reset_index()
    gy["amount_yi"] = (gy["amount_wan"] / 10000).round(2)
    gy.pivot(index="district", columns="year", values="amount_yi").fillna(0).to_csv(
        OUT / "analysis_land_district_year.csv", encoding="utf-8-sig")

    # ---------- 2. 月度对照 ----------
    lm = res.groupby("transaction_month").agg(
        land_parcels=("land_id", "size"), land_amount_wan=("transaction_price", "sum"),
        land_gfa=("planned_gfa", "sum"), premium_n=("premium_rate", lambda s: int((s > 0).sum()))).reset_index()
    lm = lm.rename(columns={"transaction_month": "month"})
    lm["land_amount_yi"] = (lm["land_amount_wan"] / 10000).round(2)
    lm["land_gfa_wan"] = (lm["land_gfa"] / 10000).round(1)
    mm = c[["month", "housing_units", "housing_area"]].merge(lm[["month", "land_parcels", "land_amount_yi", "land_gfa_wan", "premium_n"]], on="month", how="left")
    mm[["land_parcels", "land_amount_yi", "land_gfa_wan", "premium_n"]] = mm[["land_parcels", "land_amount_yi", "land_gfa_wan", "premium_n"]].fillna(0)
    mm["housing_area_wan"] = (mm["housing_area"] / 10000).round(1)
    mm.to_csv(OUT / "analysis_land_vs_housing_monthly.csv", index=False, encoding="utf-8-sig")
    mm.to_csv(CLEAN / "analysis_land_vs_housing_monthly.csv", index=False, encoding="utf-8-sig")

    # 季度对照
    mm["quarter"] = mm["month"].str[:4] + "Q" + ((mm["month"].str[5:7].astype(int) - 1) // 3 + 1).astype(str)
    q = mm.groupby("quarter").agg(housing_area_wan=("housing_area_wan", "sum"), land_gfa_wan=("land_gfa_wan", "sum"),
                                  land_amount_yi=("land_amount_yi", "sum"), land_parcels=("land_parcels", "sum")).reset_index()
    q.to_csv(OUT / "analysis_land_vs_housing_quarterly.csv", index=False, encoding="utf-8-sig")

    # ---------- 3. 房企排行 ----------
    dev = res.groupby("developer_group").agg(parcels=("land_id", "size"), amount_wan=("transaction_price", "sum"),
                                             gfa=("planned_gfa", "sum")).reset_index()
    dev["amount_yi"] = (dev["amount_wan"] / 10000).round(2)
    dev["gfa_wan"] = (dev["gfa"] / 10000).round(1)
    dev = dev.sort_values("amount_yi", ascending=False)
    dev.to_csv(OUT / "analysis_land_developer_rank.csv", index=False, encoding="utf-8-sig")
    dev.to_csv(CLEAN / "analysis_land_developer_rank.csv", index=False, encoding="utf-8-sig")

    # ---------- 4. 溢价地块清单 ----------
    prem = res[res["premium_rate"] > 0].sort_values("premium_rate", ascending=False)
    prem[["land_id", "transaction_date", "district", "location", "land_use_category", "land_area", "planned_gfa",
          "starting_price", "transaction_price", "floor_price", "premium_rate", "developer", "developer_group",
          "bidding_rounds"]].to_csv(OUT / "analysis_land_premium_list.csv", index=False, encoding="utf-8-sig")

    # ---------- 5. 光谷（东湖高新区）住宅用地明细 ----------
    gg = res[res["district"] == "东湖高新区"].sort_values("transaction_date")
    gg[["land_id", "transaction_date", "district", "location", "land_use_category", "land_area", "planned_gfa",
        "far", "starting_price", "transaction_price", "floor_price", "premium_rate", "developer",
        "developer_group", "bidding_rounds", "source_type"]].to_csv(OUT / "analysis_land_guanggu.csv", index=False, encoding="utf-8-sig")

    # ---------- 6. 竞品 ----------
    comp = pd.read_csv(CLEAN / "competitors.csv")
    comp.to_csv(OUT / "analysis_competitors.csv", index=False, encoding="utf-8-sig")

    # ---------- 7. 要点 ----------
    d25 = res[res["transaction_date"].dt.year == 2025]
    d26 = res[res["transaction_date"].dt.year == 2026]
    L = ["# 土地市场分析要点\n",
         "> 数据：武汉市自然资源和城乡建设局“成交结果—成交信息表”（2025年第1号—2026年第16号）+ 中国土地市场网成交公示补录（2026-10-16、11-13、11-24三场）；含住宅用途地块共197宗。\n",
         "## 一、总量：2025年放量、2026年缩量但溢价抬升\n",
         f"- 2025年含住宅用地成交 **{len(d25)}宗 / {d25['transaction_price'].sum()/10000:,.1f}亿元 / 规划建面 {d25['planned_gfa'].sum()/10000:,.0f}万㎡**；2026年1—11月 **{len(d26)}宗 / {d26['transaction_price'].sum()/10000:,.1f}亿元 / 规划建面 {d26['planned_gfa'].sum()/10000:,.0f}万㎡**。",
         f"- 溢价宗数：2025年 {int((d25['premium_rate']>0).sum())}宗（占 {((d25['premium_rate']>0).mean()*100):.1f}%），平均溢价率（溢价地块）{d25.loc[d25['premium_rate']>0,'premium_rate'].mean():.1f}%；2026年1—11月 {int((d26['premium_rate']>0).sum())}宗（占 {((d26['premium_rate']>0).mean()*100):.1f}%），平均 {d26.loc[d26['premium_rate']>0,'premium_rate'].mean():.1f}%。",
         "- 2026年土地市场呈“整体底价、核心高溢价”的结构性行情：多数地块由区属平台底价获取，光谷核心地块则屡创溢价新高。\n",
         "## 二、区域：东湖高新区量价齐升，武昌/经开为成交金额高地\n"]
    L.append("- 2025年以来含住宅用地成交金额前三：武昌区 170.4亿元、经济开发区 144.5亿元、东湖高新区 121.8亿元；加权平均楼面价前三：武昌区 15,164元/㎡、江岸区 13,388元/㎡、江汉区 12,575元/㎡。")
    L.append("- 东湖高新区2026年含住宅用地成交金额 38.1亿元，虽低于2025年（83.7亿元），但**溢价地块占比与溢价率全市最高**：2026年成交的7宗含住宅地块中 6宗溢价（P(2026)032号 +20.96%、P(2026)048号 +0.75%、P(2026)063号 +48.92%、P(2026)091号 +33.14%、P(2026)133号 +62.27%、P(2026)132号 +12.37%）。\n")
    L.append("## 三、2026年光谷住宅用地“地王”链条\n")
    L.append("| 成交日期 | 地块 | 竞得人 | 成交总价(亿元) | 楼面价(元/㎡) | 溢价率 |")
    L.append("|---|---|---|---:|---:|---:|")
    for _, r in gg[gg["transaction_date"].dt.year == 2026].iterrows():
        L.append(f"| {r['transaction_date'].date()} | {r['land_id']} | {r['developer_group']} | {r['transaction_price']/10000:.2f} | {r['floor_price']:,.0f} | {r['premium_rate']:.2f}% |")
    L.append("")
    L.append("## 四、房企：地方平台托底，全国性房企聚焦核心\n")
    L.append("- 2025年以来拿地金额前五（集团口径）：武汉城建集团（134.5亿元，5宗）、江夏城更集团（50.9亿元，15宗）、湖北省五八农场（44.0亿元，12宗）、招商蛇口（34.1亿元，6宗）、复地（26.4亿元，2宗）；按项目公司口径单家最高为武汉城建瑞臻（129.09亿元，3宗）。")
    L.append("- 溢价地块的竞得人包括绿城中国（P(2026)133号，14.85亿元、62.27%）、保利发展（P(2026)078号，8.92亿元、14.07%）、湖北天创（P(2026)091号 5.87亿元/33.14%、P(2025)035号 3.42亿元/30.59%）、汉成置业（P(2026)063号 7.43亿元/48.92%）、建发·金茂联合体（P(2026)132号 5.45亿元/12.37%）。\n")
    L.append("## 五、土地与住宅：2026年供地节奏与成交热度同向\n")
    L.append("- 季度看，2026年Q1—Q4含住宅用地成交金额分别为 25.7、21.4、42.9、87.1亿元；Q4集中推出11月13日（14宗）、11月24日（15宗）两场共29宗地、成交87.68亿元，为2026年供给高峰，与住宅成交的年末冲量同步。")
    L.append("- 分化信号：东西湖区、汉阳区、新洲区、蔡甸区2026年仍有含住宅用地成交，但住宅成交面积同比为负（-45.6%、-7.2%、-60.2%、-73.2%），属于“土地活跃但住宅走弱”的区域。")
    L.append("")
    (DOC / "土地市场分析要点.md").write_text("\n".join(L), encoding="utf-8")
    print("土地分析输出：", OUT)
    print("\n".join(L))


if __name__ == "__main__":
    main()