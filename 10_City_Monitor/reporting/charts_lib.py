# -*- coding: utf-8 -*-
"""
reporting/charts_lib.py
看板与季报共用的图表库：全部从 data/processed/*.csv 读取，输出到 output/charts/。
"""
from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

import theme

MODULE_DIR = Path(__file__).resolve().parents[1]
PROC = MODULE_DIR / "data" / "processed"
CHARTS = MODULE_DIR / "output" / "charts"


def _load():
    city = pd.read_csv(PROC / "city_monthly_indicators.csv", dtype={"month": str})
    dist = pd.read_csv(PROC / "district_monthly_indicators.csv", dtype={"month": str})
    sc = pd.read_csv(PROC / "city_scorecard.csv")
    return city, dist, sc


# ---------------------------------------------------------------------
def chart_sales_trend(city: pd.DataFrame) -> Path:
    d = city[city["month"] >= "2024-01"].reset_index(drop=True)
    fig, ax = plt.subplots(figsize=(11.6, 4.6))
    x = np.arange(len(d))
    colors = [theme.NAVY if m >= "2026-01" else (theme.TEAL if m >= "2025-01" else theme.LIGHT) for m in d["month"]]
    ax.bar(x, d["housing_area_wm"], color=colors, width=0.72, label="当月成交面积（万㎡）")
    ax.plot(x, d["housing_area_ma3"], color=theme.GOLD, lw=2.0, label="3个月移动平均")
    ax.set_xticks(x[::2]); ax.set_xticklabels(d["month"][::2], rotation=45, ha="right", fontsize=7.5)
    ax.set_ylabel("万㎡")
    ax2 = ax.twinx()
    ax2.plot(x, d["housing_area_yoy"], color=theme.RED, lw=1.5, ls="-", marker="o", ms=2.5, label="单月同比（%，右）")
    ax2.axhline(0, color="#999999", lw=0.7, ls=":")
    ax2.set_ylabel("同比 %")
    ax2.grid(False)
    last = d.iloc[-1]
    ax.set_title(f"全市商品住房成交：2026年1—11月累计 938.7 万㎡（{d['housing_area_ytd_yoy'].iloc[-1]:+.1f}%），11月 {last['housing_area_wm']:.1f} 万㎡（{last['housing_area_yoy']:+.1f}%）",
                 fontsize=11.5, fontweight="bold", loc="left")
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8, ncol=3)
    return theme.save(fig, CHARTS / "d1_sales_trend.png")


def chart_district_share(dist: pd.DataFrame) -> Path:
    d26 = dist[dist["month"].between("2026-01", "2026-11")].groupby("district", as_index=False).agg(a26=("housing_area", "sum"))
    d25 = dist[dist["month"].between("2025-01", "2025-11")].groupby("district", as_index=False).agg(a25=("housing_area", "sum"))
    m = d26.merge(d25, on="district", how="left")
    m["share26"] = m["a26"] / m["a26"].sum() * 100
    m["share25"] = m["a25"] / m["a25"].sum() * 100
    m["chg"] = m["share26"] - m["share25"]
    m = m.sort_values("share26", ascending=False).head(10).sort_values("share26")
    fig, ax = plt.subplots(figsize=(9.8, 5.0))
    y = np.arange(len(m))
    ax.barh(y + 0.19, m["share26"], height=0.37, color=theme.NAVY, label="2026年1—11月份额")
    ax.barh(y - 0.19, m["share25"], height=0.37, color=theme.LIGHT, label="2025年1—11月份额")
    for i, (_, r) in enumerate(m.iterrows()):
        col = theme.RED if r["chg"] < 0 else theme.GREEN
        ax.text(max(r["share26"], r["share25"]) + 0.3, i, f"{r['share26']:.1f}%（{r['chg']:+.1f}pp）", va="center", fontsize=8.2, color=col)
    ax.set_yticks(y); ax.set_yticklabels(m["district"], fontsize=9)
    ax.set_xlim(0, max(m["share26"].max() * 1.45, 24))
    ax.set_xlabel("成交面积份额（%）")
    ax.set_title("区域份额 TOP10：东湖高新区 20.3% 居首、一年提升 14.3 个百分点", fontsize=11.5, fontweight="bold", loc="left")
    ax.legend(loc="lower right", frameon=False, fontsize=8)
    return theme.save(fig, CHARTS / "d2_district_share.png")


def chart_macro_link(city: pd.DataFrame) -> Path:
    d = city[city["month"] >= "2025-01"].reset_index(drop=True)
    fig, ax = plt.subplots(figsize=(11.2, 4.5))
    x = np.arange(len(d))
    ax.plot(x, d["housing_area_ytd_yoy"], color=theme.NAVY, lw=2.2, marker="o", ms=3, label="武汉成交面积累计同比（%）")
    ax.plot(x, d["national_sales_yoy"], color=theme.GOLD, lw=2.0, ls="--", label="全国新建商品房销售面积累计同比（%）")
    ax.axhline(0, color="#888888", lw=0.8)
    ax.set_xticks(x[::2]); ax.set_xticklabels(d["month"][::2], rotation=45, ha="right", fontsize=8)
    ax.set_ylabel("累计同比 %")
    ax2 = ax.twinx()
    ax2.step(x, d["lpr_5y"], where="mid", color="#7F8C8D", lw=1.4, label="5年期以上LPR（%，右）")
    ax2.set_ylim(3.2, 3.9); ax2.set_yticks([3.2, 3.4, 3.6, 3.8]); ax2.set_ylabel("LPR %"); ax2.grid(False)
    last = d.iloc[-1]
    ax.set_title(f"武汉 vs 全国：2026年1—11月武汉 {last['housing_area_ytd_yoy']:+.1f}% vs 全国 {last['national_sales_yoy']:+.1f}%，武汉韧性显著强于全国", fontsize=11.5, fontweight="bold", loc="left")
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="lower left", frameon=False, fontsize=8, ncol=3)
    return theme.save(fig, CHARTS / "d3_macro_link.png")


def chart_price_index(city: pd.DataFrame) -> Path:
    d = city[city["new_price_yoy"].notna()].reset_index(drop=True)
    x = np.arange(len(d))
    fig, ax = plt.subplots(figsize=(10.6, 4.3))
    ax.plot(x, d["new_price_yoy"] - 100, color=theme.NAVY, lw=2.1, marker="o", ms=3, label="新建商品住宅 同比（%）")
    ax.plot(x, d["second_price_yoy"] - 100, color=theme.RED, lw=1.8, ls="--", label="二手住宅 同比（%）")
    ax.axhline(0, color="#888888", lw=0.8)
    ax.set_xticks(x[::2]); ax.set_xticklabels(d["month"][::2], rotation=45, ha="right", fontsize=8)
    ax.set_ylabel("同比 %（70城指数 −100）")
    last = d.iloc[-1]
    ax.set_title(f"价格：武汉新房同比 {last['new_price_yoy'] - 100:+.1f}%、二手 {last['second_price_yoy'] - 100:+.1f}%（{last['month']}），二手房跌幅仍深", fontsize=11.5, fontweight="bold", loc="left")
    ax.legend(frameon=False, loc="lower right", fontsize=8.5)
    return theme.save(fig, CHARTS / "d4_price_index.png")


def chart_land_monthly(city: pd.DataFrame) -> Path:
    d = city[city["month"] >= "2025-01"].reset_index(drop=True)
    x = np.arange(len(d))
    fig, ax = plt.subplots(figsize=(11.2, 4.4))
    ax.bar(x, d["land_res_amount_yi"], color=[theme.RED if (pd.notna(v) and v > 10) else theme.TEAL for v in d["land_res_amount_yi"]], width=0.7, label="含住宅用地成交金额（亿元）")
    ax.set_xticks(x[::2]); ax.set_xticklabels(d["month"][::2], rotation=45, ha="right", fontsize=7.5)
    ax.set_ylabel("亿元")
    ax2 = ax.twinx()
    seg = d["land_premium_share"].fillna(0)
    ax2.plot(x, seg, color=theme.GOLD, lw=2.0, marker="o", ms=3, label="溢价宗数占比（%，右）")
    ax2.set_ylim(0, 100); ax2.set_ylabel("溢价占比 %"); ax2.grid(False)
    ax.set_title("土地市场：2026年1—11月含住宅用地成交 176.97 亿元、49 宗，溢价宗数占比 16.3%；11月 71.9 亿元（含133/132号）", fontsize=11.0, fontweight="bold", loc="left")
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8)
    return theme.save(fig, CHARTS / "d5_land_monthly.png")


# ---------------------------------------------------------------------
def chart_national() -> Path:
    nat = pd.read_csv(PROC / "macro_national_monthly.csv")
    nat = nat.sort_values("period").reset_index(drop=True)
    fig, ax = plt.subplots(figsize=(9.4, 4.9))
    x = np.arange(len(nat))
    ax.plot(x, nat["sales_area_yoy"], color=theme.NAVY, lw=2.1, label="新建商品房销售面积 累计同比")
    ax.plot(x, nat["sales_amt_yoy"], color=theme.TEAL, lw=1.6, ls="--", label="销售额 累计同比")
    ax.plot(x, nat["invest_yoy"], color=theme.RED, lw=2.0, label="房地产开发投资 累计同比")
    ax.plot(x, nat["new_start_yoy"], color=theme.GOLD, lw=1.8, ls="-.", label="新开工面积 累计同比")
    ax.axhline(0, color="#888888", lw=0.8)
    ax.set_xticks(x[::2]); ax.set_xticklabels(nat["period"][::2], rotation=45, ha="right", fontsize=8)
    ax.set_ylabel("累计同比 %")
    last = nat.iloc[-1]
    ax.set_title(f"全国房地产开发：1—11月投资 {last['invest_yoy']:.1f}%、新开工 {last['new_start_yoy']:.1f}%、销售面积 {last['sales_area_yoy']:.1f}%（累计同比）",
                 fontsize=11.5, fontweight="bold", loc="left")
    ax.legend(frameon=False, loc="lower left", fontsize=8.2, ncol=2)
    return theme.save(fig, CHARTS / "q_national.png")


def chart_national_inventory() -> Path:
    nat = pd.read_csv(PROC / "macro_national_monthly.csv").sort_values("period").reset_index(drop=True)
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    x = np.arange(len(nat))
    ax.bar(x, nat["inventory_wm"] / 1e4, color=theme.LIGHT, width=0.7, label="商品房待售面积（亿㎡）")
    ax.set_xticks(x[::2]); ax.set_xticklabels(nat["period"][::2], rotation=45, ha="right", fontsize=8)
    ax.set_ylabel("亿㎡")
    ax2 = ax.twinx()
    ax2.plot(x, nat["inventory_yoy"], color=theme.NAVY, lw=2.0, marker="o", ms=3, label="待售面积同比（%，右）")
    ax2.axhline(0, color="#888888", lw=0.7); ax2.grid(False); ax2.set_ylabel("同比 %")
    last = nat.iloc[-1]
    ax.set_title(f"全国库存：11月末商品房待售 {last['inventory_wm'] / 1e4:.2f} 亿㎡（同比 {last['inventory_yoy']:+.1f}%），库存仍在高位", fontsize=11.5, fontweight="bold", loc="left")
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8)
    return theme.save(fig, CHARTS / "q_national_inventory.png")


def chart_annual() -> Path:
    ann = pd.read_csv(PROC / "macro_wuhan_annual.csv").sort_values("year")
    years = ann["year"].astype(str).tolist()
    fig, axes = plt.subplots(1, 3, figsize=(11.6, 3.4))
    # GDP & 收入增速
    axes[0].bar(np.arange(len(years)) - 0.18, ann["gdp_growth_pct"], width=0.36, color=theme.NAVY, label="GDP 增速")
    axes[0].bar(np.arange(len(years)) + 0.18, ann["income_growth_pct"], width=0.36, color=theme.TEAL, label="居民人均可支配收入增速")
    axes[0].set_xticks(range(len(years))); axes[0].set_xticklabels(years); axes[0].set_ylim(0, 8)
    axes[0].set_title("GDP 与居民收入增速（%）", fontsize=10, fontweight="bold")
    axes[0].legend(fontsize=7, frameon=False, loc="upper right")
    # 房地产投资增速
    axes[1].bar(np.arange(len(years)), ann["re_invest_growth_pct"], color=[theme.RED if v < 0 else theme.GREEN for v in ann["re_invest_growth_pct"]], width=0.5)
    for i, v in enumerate(ann["re_invest_growth_pct"]):
        axes[1].text(i, v + (0.3 if v >= 0 else -0.9), f"{v:+.1f}%", ha="center", fontsize=8)
    axes[1].axhline(0, color="#777777", lw=0.8)
    axes[1].set_xticks(range(len(years))); axes[1].set_xticklabels(years)
    axes[1].set_title("武汉房地产开发投资增速（%）", fontsize=10, fontweight="bold")
    # 年末常住人口
    axes[2].plot(np.arange(len(years)), ann["population_wan"], color=theme.NAVY, lw=2, marker="o")
    for i, v in enumerate(ann["population_wan"]):
        axes[2].text(i, v + 1.5, f"{v:.0f}", ha="center", fontsize=8)
    axes[2].set_ylim(ann["population_wan"].min() - 20, ann["population_wan"].max() + 15)
    axes[2].set_xticks(range(len(years))); axes[2].set_xticklabels(years)
    axes[2].set_title("年末常住人口（万人）", fontsize=10, fontweight="bold")
    fig.tight_layout()
    return theme.save(fig, CHARTS / "q_annual.png", tight=False)


def chart_pipeline(city: pd.DataFrame) -> Path:
    d = city[city["land_gfa_12m_wm"].notna()].reset_index(drop=True)
    x = np.arange(len(d))
    fig, ax = plt.subplots(figsize=(9.8, 4.2))
    ax.bar(x - 0.2, d["land_gfa_12m_wm"], width=0.4, color=theme.TEAL, label="近12月含住宅用地成交建面（万㎡）")
    ax.bar(x + 0.2, d["housing_area_12m_wm"], width=0.4, color=theme.LIGHT, label="近12月商品住房成交面积（万㎡）")
    ax.set_xticks(x); ax.set_xticklabels(d["month"], rotation=45, ha="right", fontsize=8)
    ax.set_ylabel("万㎡")
    ax2 = ax.twinx()
    ax2.plot(x, d["supply_pipeline_ratio"], color=theme.GOLD, lw=2.1, marker="o", label="潜在供应比（倍，右）")
    ax2.set_ylim(0, 1.4); ax2.set_ylabel("倍"); ax2.grid(False)
    ax.set_title("供给领先：近12月土地成交建面 ≈ 同期成交面积，潜在供应比 0.83—1.0（土地→入市约 12—18 个月）", fontsize=10.5, fontweight="bold", loc="left")
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=7.6, ncol=3)
    return theme.save(fig, CHARTS / "q_pipeline.png")


def chart_corr(corr: pd.DataFrame) -> Path:
    p = corr.pivot_table(index="factor", columns="lag", values="corr", sort=False)
    labels = [f.replace("（累计）", "").replace("5年期以上", "5Y ") for f in p.index]
    fig, ax = plt.subplots(figsize=(8.6, 3.8))
    im = ax.imshow(p.values.astype(float), cmap="RdBu_r", vmin=-1, vmax=1, aspect="auto")
    for i in range(p.shape[0]):
        for j in range(p.shape[1]):
            v = p.values[i, j]
            ax.text(j, i, "—" if pd.isna(v) else f"{v:+.2f}", ha="center", va="center", fontsize=8.5,
                    color="white" if (pd.notna(v) and abs(v) > 0.6) else "#222222")
    ax.set_xticks(range(p.shape[1])); ax.set_xticklabels([f"滞后{l}月" for l in p.columns], fontsize=8.5)
    ax.set_yticks(range(p.shape[0])); ax.set_yticklabels(labels, fontsize=8.2)
    ax.grid(False)
    ax.set_title("相关系数：武汉成交累计同比 × 宏观因子（2025-01—2026-11，n=16—23）", fontsize=10.5, fontweight="bold", loc="left")
    fig.colorbar(im, ax=ax, fraction=0.025, pad=0.02)
    return theme.save(fig, CHARTS / "q_corr.png")


def chart_scenario(sc: pd.DataFrame) -> Path:
    fig, ax = plt.subplots(figsize=(8.8, 3.6))
    x = np.arange(len(sc))
    colors = [theme.GREEN, theme.NAVY, theme.RED]
    ax.bar(x, sc["wh_area_2027_wm"], color=colors, width=0.55)
    for i, (_, r) in enumerate(sc.iterrows()):
        ax.text(i, r["wh_area_2027_wm"] + 18, f"{r['wh_area_2027_wm']:,.0f} 万㎡\n({r['wh_sales_yoy_model']:+.1f}%)", ha="center", fontsize=9)
    ax.set_xticks(x); ax.set_xticklabels([f"{r['scenario']}\n(全国 {r['national_sales_yoy']:.0f}%)" for _, r in sc.iterrows()], fontsize=9)
    ax.set_ylim(0, sc["wh_area_2027_wm"].max() * 1.32)
    ax.set_ylabel("2027 年商品住房成交面积预测（万㎡）")
    ax.set_title("2027 年情景传导：全国销售同比 → 武汉成交面积（弹性 β≈3.2）", fontsize=10.5, fontweight="bold", loc="left")
    return theme.save(fig, CHARTS / "q_scenario.png")


def build_all():
    city, dist, sc = _load()
    paths = [
        chart_sales_trend(city), chart_district_share(dist), chart_macro_link(city),
        chart_price_index(city), chart_land_monthly(city),
        chart_national(), chart_national_inventory(), chart_annual(),
        chart_pipeline(city), chart_corr(pd.read_csv(PROC / "macro_correlation.csv")),
        chart_scenario(pd.read_csv(PROC / "macro_scenarios.csv")),
    ]
    return paths


if __name__ == "__main__":
    ps = build_all()
    print("charts:", len(ps))
    for p in ps:
        print(" ", p.name)