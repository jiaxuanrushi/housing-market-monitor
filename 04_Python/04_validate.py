# -*- coding: utf-8 -*-
"""
04_validate.py
数据质量核验：对清洗后的住宅成交与土地成交数据逐项校验，并生成
09_Documentation/数据质量核验报告.md
"""
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
CLEAN = ROOT / "02_Clean_Data"
DOC = ROOT / "09_Documentation"
DOC.mkdir(parents=True, exist_ok=True)

lines = []
ok_all = True


def log(s=""):
    print(s)
    lines.append(s)


def check(name, cond, detail=""):
    global ok_all
    flag = "✅ 通过" if cond else "❌ 未通过"
    if not cond:
        ok_all = False
    log(f"- {flag}｜{name}{('：' + detail) if detail else ''}")
    return cond


def main():
    h = pd.read_csv(CLEAN / "housing_monthly.csv", dtype={"month": str})
    c = pd.read_csv(CLEAN / "city_monthly_total.csv", dtype={"month": str})
    l = pd.read_csv(CLEAN / "land_transactions.csv", dtype={"land_id": str})

    log("# 数据质量核验报告")
    log("")
    log("> 由 `04_Python/04_validate.py` 自动生成，所有校验基于 `02_Clean_Data/` 下的清洗结果。")
    log("")
    log("## 一、住宅成交数据（housing_monthly / city_monthly_total）")
    log("")

    months = sorted(h["month"].unique())
    expect = pd.period_range("2024-01", "2026-11", freq="M").astype(str).tolist()
    check("月份完整（2024-01至2026-11，共35个月）", months == expect and len(months) == 35,
          f"实际 {len(months)} 个月：{months[0]} ~ {months[-1]}")
    check("无重复的“月份+区域”记录", not h.duplicated(["month", "district"]).any(),
          f"区域明细 {len(h)} 行，重复 {int(h.duplicated(['month', 'district']).sum())} 行")
    check("全市合计表每月 1 行且无重复", len(c) == 35 and not c["month"].duplicated().any(), f"{len(c)} 行")

    num_cols = ["housing_units", "housing_area", "office_units", "office_area", "commercial_units",
                "commercial_area", "other_units", "other_area", "total_units", "total_area"]
    s = h.groupby("month")[num_cols].sum().reset_index()
    m = s.merge(c[["month"] + num_cols], on="month", suffixes=("_sum", "_tot"))
    max_diff = {col: float((m[col + "_sum"] - m[col + "_tot"]).abs().max()) for col in num_cols}
    check("各区域汇总 = 官方全市合计（10个字段、35个月逐项核对）",
          max(max_diff.values()) < 0.01,
          "最大绝对差：" + "，".join(f"{k}={v:.2f}" for k, v in max_diff.items() if v > 0) if max(max_diff.values()) >= 0.01 else "全部字段最大绝对差均为 0.00")
    check("字段无缺失值", int(h[num_cols].isna().sum().sum()) == 0 and int(c[num_cols].isna().sum().sum()) == 0)
    check("无非负异常值", bool((h[num_cols] >= 0).all().all() and (c[num_cols] >= 0).all().all()))
    check("套数为整数", all(str(h[x].dtype).startswith("int") for x in ["housing_units", "office_units", "commercial_units", "other_units", "total_units"]))

    # 区域变化
    d_by_month = h.groupby("month")["district"].apply(lambda x: tuple(sorted(x)))
    changes = [(mm, set(d_by_month.iloc[i]) - set(d_by_month.iloc[i - 1])) for i, mm in enumerate(d_by_month.index) if i > 0 and set(d_by_month.iloc[i]) != set(d_by_month.iloc[i - 1])]
    change_txt = "；".join(f"{mm} 新增 {','.join(sorted(extra))}" for mm, extra in changes)
    check("行政区划/统计区域变化已记录", len(changes) == 1 and "长江新区" in change_txt, change_txt or "无变化")
    log(f"- 区域数变化：2024-01至2025-04为 15 个区域；2025-05起新增“长江新区”，共 16 个区域。")
    log("")
    log("**年度合计概览（商品住房）：**")
    log("")
    log("| 年份 | 商品住房成交套数 | 商品住房成交面积(万㎡) | 商品房总成交套数 | 商品房总成交面积(万㎡) |")
    log("|---|---:|---:|---:|---:|")
    for y in ["2024", "2025", "2026"]:
        cc = c[c["month"].str.startswith(y)]
        log(f"| {y}{'(1-11月)' if y == '2026' else ''} | {int(cc['housing_units'].sum()):,} | {cc['housing_area'].sum()/10000:,.2f} | {int(cc['total_units'].sum()):,} | {cc['total_area'].sum()/10000:,.2f} |")
    log("")

    # ---------------- land ----------------
    log("## 二、土地成交数据（land_transactions）")
    log("")
    check("地块编号唯一不重复", not l["land_id"].duplicated().any(),
          f"{len(l)} 条记录，唯一地块 {l['land_id'].nunique()} 个")
    check("每条记录均有公开来源 URL", l["source_url"].notna().all() and (l["source_url"].str.startswith("http")).all(),
          f"官方成交信息表 {int((l['source_type'] == '官方成交信息表').sum())} 条，成交公示补录 {int((l['source_type'] != '官方成交信息表').sum())} 条")
    dated = l[l["transaction_date"].notna() & (l["transaction_date"] != "")]
    check("成交日期在 2025-01-01 至 2026-11-30 区间内", bool((dated["transaction_date"] >= "2025-01-01").all() and (dated["transaction_date"] <= "2026-11-30").all()),
          f"{dated['transaction_date'].min()} ~ {dated['transaction_date'].max()}")
    nod = l[(l["transaction_date"].isna()) | (l["transaction_date"] == "")]
    log(f"- 说明｜成交日期缺失 {len(nod)} 条（{','.join(nod['land_id'])}），原始官方成交信息表该单元格为空，已保留并列入缺失清单。")

    # 091 复算
    r = l[l["land_id"] == "P(2026)091号"].iloc[0]
    fp = r["transaction_price"] * 10000 / r["planned_gfa"]
    pr = (r["transaction_price"] - r["starting_price"]) / r["starting_price"] * 100
    check("P(2026)091号 楼面价程序复算", abs(fp - 8736.97) < 0.1, f"58,660×10,000÷67,140 = {fp:,.2f} 元/㎡（公开报道 8,737 元/㎡）")
    check("P(2026)091号 溢价率程序复算", abs(pr - 33.14) < 0.01, f"(58,660−44,060)÷44,060 = {pr:.2f}%（公开报道 33.14%）")
    check("P(2026)091号 容积率复算", abs(r["planned_gfa"] / r["land_area"] - 1.5) < 0.01, f"67,140÷44,760 = {r['planned_gfa'] / r['land_area']:.2f}（报道 1.5）")

    # 全量复算一致性
    sub = l[l["floor_price"].notna()]
    rec = (sub["transaction_price"] * 10000 / sub["planned_gfa"]).round(2)
    check("全部可计算记录的楼面价与公式一致", bool(((rec - sub["floor_price"]).abs() < 0.05).all()), f"校验 {len(sub)} 条")
    sub2 = l[l["premium_rate"].notna()]
    rec2 = ((sub2["transaction_price"] - sub2["starting_price"]) / sub2["starting_price"] * 100).round(2)
    check("全部可计算记录的溢价率与公式一致", bool(((rec2 - sub2["premium_rate"]).abs() < 0.05).all()), f"校验 {len(sub2)} 条")
    check("溢价率非负、成交价不低于起始价", bool((l["premium_rate"].dropna() >= -0.001).all() and (l.dropna(subset=["starting_price"]).eval("transaction_price >= starting_price - 0.001")).all()))

    log("")
    log("**土地成交数据结构：**")
    log("")
    log("| 用途分类 | 宗数 | 成交总价(亿元) | 规划建面(万㎡) |")
    log("|---|---:|---:|---:|")
    for cat in ["纯住宅", "住宅兼商业", "其他含住宅的综合", "非住宅"]:
        ss = l[l["land_use_category"] == cat]
        log(f"| {cat} | {len(ss)} | {ss['transaction_price'].sum()/10000:,.2f} | {ss['planned_gfa'].sum()/10000:,.2f} |")
    log("")
    log("**分年度（住宅类，即含住宅/居住/商住用途）：**")
    log("")
    log("| 年份 | 宗数 | 成交总价(亿元) | 规划建面(万㎡) | 有溢价地块数 | 平均溢价率(%) |")
    log("|---|---:|---:|---:|---:|---:|")
    res = l[l["is_residential"] == 1]
    for y in ["2025", "2026"]:
        ss = res[res["transaction_year"] == y]
        prem = ss[ss["premium_rate"] > 0]
        log(f"| {y} | {len(ss)} | {ss['transaction_price'].sum()/10000:,.2f} | {ss['planned_gfa'].sum()/10000:,.2f} | {len(prem)} | {prem['premium_rate'].mean():.2f} |")
    log("")
    log("**字段覆盖率：**")
    log("")
    log("| 字段 | 非空记录数 | 覆盖率 |")
    log("|---|---:|---:|")
    for col in ["planned_gfa", "starting_price", "floor_price", "premium_rate", "bidder_count", "bidding_rounds", "far"]:
        nn = int(l[col].notna().sum())
        log(f"| {col} | {nn} | {nn/len(l)*100:.1f}% |")
    log("")
    log(f"**结论：{'全部校验通过' if ok_all else '存在未通过项，请检查'}。**")

    (DOC / "数据质量核验报告.md").write_text("\n".join(lines), encoding="utf-8")
    print("\n报告已写入", DOC / "数据质量核验报告.md")


if __name__ == "__main__":
    main()