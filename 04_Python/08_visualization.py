# -*- coding: utf-8 -*-
"""
08_visualization.py
自动生成 10 张核心研究图表 -> 07_Charts/
  01 武汉住宅成交趋势（折线+柱）
  02 各区域市场份额（排序条形图）
  03 区域月度成交表现（热力图）
  04 区域市场变化（四象限散点图）
  05 套均成交面积（趋势图）
  06 土地成交金额（柱状图）
  07 土地楼面价分布（箱线图）
  08 房企拿地排名（条形图）
  09 土地与住宅市场对比（分面折线图）
  10 光谷地块竞品定位（气泡图）
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib import font_manager as fm
from matplotlib.patches import Patch

ROOT = Path(__file__).resolve().parents[1]
CLEAN = ROOT / "02_Clean_Data"
ANA = CLEAN / "analysis"
CHARTS = ROOT / "07_Charts"
CHARTS.mkdir(exist_ok=True)

# ---- 中文字体（Linux 云主机 / Windows 本地自适应） ----
_FONT_CANDS = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc",
]
FONT_PATH = next((p for p in _FONT_CANDS if Path(p).exists()), None)
if FONT_PATH:
    fm.fontManager.addfont(FONT_PATH)
    font_name = fm.FontProperties(fname=FONT_PATH).get_name()
else:
    font_name = "DejaVu Sans"
plt.rcParams["font.sans-serif"] = [font_name, "Noto Sans CJK JP", "Microsoft YaHei", "SimHei", "DejaVu Sans"]
plt.rcParams["font.sans-serif"] = [font_name, "Noto Sans CJK JP", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 150
plt.rcParams["savefig.dpi"] = 150
plt.rcParams["axes.edgecolor"] = "#BBBBBB"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["axes.grid"] = True
plt.rcParams["grid.color"] = "#E6E6E6"
plt.rcParams["grid.linewidth"] = 0.7
plt.rcParams["axes.axisbelow"] = True
plt.rcParams["font.size"] = 10

NAVY = "#1F3864"
TEAL = "#2E86AB"
GOLD = "#C9A227"
RED = "#C0392B"
GRAY = "#9AA5B1"
LIGHT = "#D6DCE5"

h = pd.read_csv(CLEAN / "housing_monthly.csv", dtype={"month": str})
c = pd.read_csv(CLEAN / "city_monthly_total.csv", dtype={"month": str})
land = pd.read_csv(CLEAN / "land_transactions.csv", dtype={"land_id": str})
land["transaction_date"] = pd.to_datetime(land["transaction_date"], errors="coerce")
res = land[land["is_residential"] == 1].copy()
comp = pd.read_csv(CLEAN / "competitors.csv")


def save(fig, name):
    fig.tight_layout()
    p = CHARTS / name
    fig.savefig(p, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("saved", p.name)


# =========================================================
# 01 武汉住宅成交趋势
# =========================================================
def chart01():
    d = pd.read_csv(ANA / "analysis_market_monthly.csv", dtype={"month": str})
    fig, ax = plt.subplots(figsize=(12, 5.6))
    x = np.arange(len(d))
    colors = [NAVY if m >= "2025-01" else LIGHT for m in d["month"]]
    ax.bar(x, d["housing_area"] / 10000, color=colors, width=0.72, label="商品住房成交面积（万㎡）")
    ax.plot(x, d["ma3_area"] / 10000, color=GOLD, lw=2.2, label="三个月移动平均")
    ax.set_xticks(x[::2])
    ax.set_xticklabels(d["month"][::2], rotation=45, ha="right", fontsize=8.5)
    ax.set_ylabel("成交面积（万㎡）")
    ax.set_title("武汉商品住房成交趋势：2026年1—11月同比-3.9%，成交呈“前高后低”", fontsize=13, fontweight="bold", loc="left")
    ax.legend(loc="upper left", frameon=False, ncol=2)
    # 标注
    for m, txt in [("2024-12", "2024-12\n318.9万㎡"), ("2025-12", "2025-12\n243.3万㎡"), ("2026-03", "2026-03\n148.8万㎡"), ("2026-11", "2026-11\n66.3万㎡")]:
        i = int(d.index[d["month"] == m][0])
        v = d.loc[i, "housing_area"] / 10000
        ax.annotate(txt, xy=(i, v), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=8, color="#333333")
    ax.set_ylim(0, 400)
    save(fig, "01_武汉住宅成交趋势.png")


# =========================================================
# 02 各区域市场份额
# =========================================================
def chart02():
    q = pd.read_csv(CLEAN / "analysis_district_quadrant.csv")
    q = q.sort_values("share_2026_pct")
    fig, ax = plt.subplots(figsize=(10.5, 6.4))
    y = np.arange(len(q))
    ax.barh(y + 0.2, q["share_2026_pct"], height=0.38, color=NAVY, label="2026年1—11月份额")
    ax.barh(y - 0.2, q["share_2025_pct"], height=0.38, color=LIGHT, label="2025年1—11月份额")
    for i, (_, r) in enumerate(q.iterrows()):
        chg = r["share_change_pp"]
        col = RED if chg < 0 else "#1E8449"
        ax.text(max(r["share_2026_pct"], r["share_2025_pct"]) + 0.3, i, f"{r['share_2026_pct']:.1f}%（{chg:+.1f}pp）", va="center", fontsize=8.5, color=col)
    ax.set_yticks(y)
    ax.set_yticklabels(q["district"])
    ax.set_xlabel("成交面积市场份额（%）")
    ax.set_xlim(0, 27)
    ax.set_title("各区域市场份额：东湖高新区份额升至20.3%，一年提升14.3个百分点", fontsize=13, fontweight="bold", loc="left")
    ax.legend(loc="lower right", frameon=False)
    save(fig, "02_各区域市场份额.png")


# =========================================================
# 03 区域月度成交热力图
# =========================================================
def chart03():
    heat = pd.read_csv(ANA / "analysis_heatmap_district_month.csv", index_col=0)
    q = pd.read_csv(CLEAN / "analysis_district_quadrant.csv").sort_values("area_2026_1_11", ascending=False)
    order = [d for d in q["district"] if d in heat.index]
    heat = heat.loc[order]
    fig, ax = plt.subplots(figsize=(13, 6.4))
    im = ax.imshow(heat.values, aspect="auto", cmap="YlGnBu", vmin=0, vmax=np.nanpercentile(heat.values, 97))
    ax.set_xticks(range(len(heat.columns)))
    ax.set_xticklabels([m[2:] for m in heat.columns], rotation=45, ha="right", fontsize=7.5)
    ax.set_yticks(range(len(heat.index)))
    ax.set_yticklabels(heat.index, fontsize=9)
    ax.grid(False)
    cb = fig.colorbar(im, ax=ax, fraction=0.025, pad=0.01)
    cb.set_label("商品住房成交面积（万㎡）")
    ax.set_title("区域月度成交表现（2025-01至2026-11，万㎡）：东湖高新区自2026年3月起持续高热度", fontsize=13, fontweight="bold", loc="left")
    save(fig, "03_区域月度成交热力图.png")


# =========================================================
# 04 区域四象限
# =========================================================
def chart04():
    q = pd.read_csv(CLEAN / "analysis_district_quadrant.csv")
    fig, ax = plt.subplots(figsize=(11, 6.8))
    sizes = q["area_2026_wan"] * 14 + 30
    colors = np.where(q["yoy_pct"] >= 0, TEAL, RED)
    ax.scatter(q["area_2025_wan"], q["yoy_pct"], s=sizes, c=colors, alpha=0.65, edgecolors="white")
    for _, r in q.iterrows():
        ax.annotate(r["district"], (r["area_2025_wan"], r["yoy_pct"]), xytext=(6, 6), textcoords="offset points", fontsize=8.5)
    med = q["area_2025_wan"].median()
    ax.axvline(med, color="#888888", ls="--", lw=1)
    ax.axhline(0, color="#888888", ls="--", lw=1)
    ax.text(med + 2, 215, "规模大且增长（明星）", fontsize=9, color="#555555")
    ax.text(med + 2, -95, "规模大但下滑（承压）", fontsize=9, color="#555555")
    ax.text(2, 215, "规模小但高增长（机会）", fontsize=9, color="#555555")
    ax.text(2, -95, "规模小且下滑（收缩）", fontsize=9, color="#555555")
    ax.set_xlabel("2025年1—11月商品住房成交面积（万㎡，规模）")
    ax.set_ylabel("2026年1—11月成交面积同比（%）")
    ax.set_title("区域市场四象限：东湖高新区“规模+增长”双高，蔡甸/青山/新洲/东西湖显著承压", fontsize=13, fontweight="bold", loc="left")
    ax.set_ylim(-105, 250)
    ax.set_xlim(0, q["area_2025_wan"].max() * 1.15)
    save(fig, "04_区域市场变化_四象限.png")


# =========================================================
# 05 套均成交面积趋势
# =========================================================
def chart05():
    d = pd.read_csv(ANA / "analysis_market_monthly.csv", dtype={"month": str})
    fig, ax = plt.subplots(figsize=(12, 5.2))
    x = np.arange(len(d))
    ax.plot(x, d["avg_area_per_unit"], color=NAVY, lw=2, marker="o", ms=3.5)
    # 年度均值线
    for y, c_ in [("2024", GRAY), ("2025", TEAL), ("2026", GOLD)]:
        s = d[d["month"].str.startswith(y)]
        v = s["housing_area"].sum() / s["housing_units"].sum()
        ax.hlines(v, x[s.index[0]], x[s.index[-1]], colors=c_, ls="--", lw=1.4)
        ax.text(x[s.index[-1]] - 0.5, v + 2.5, f"{y}年均{v:.1f}㎡", ha="right", fontsize=8.5, color=c_)
    ax.set_xticks(x[::2])
    ax.set_xticklabels(d["month"][::2], rotation=45, ha="right", fontsize=8.5)
    ax.set_ylabel("套均成交面积（㎡）")
    ax.set_title("套均成交面积：2026年1—11月回升至118.3㎡——结构性回升，东湖高新区套均反而下降", fontsize=13, fontweight="bold", loc="left")
    save(fig, "05_套均成交面积趋势.png")


# =========================================================
# 06 土地成交金额
# =========================================================
def chart06():
    gy = pd.read_csv(ANA / "analysis_land_district_year.csv", index_col=0).fillna(0)
    gy.columns = [str(int(float(c_))) for c_ in gy.columns]
    for y in ["2025", "2026"]:
        if y not in gy.columns:
            gy[y] = 0
    gy["tot"] = gy["2025"] + gy["2026"]
    gy = gy.sort_values("tot", ascending=True).tail(12)
    fig, ax = plt.subplots(figsize=(10.5, 6.2))
    y = np.arange(len(gy))
    ax.barh(y, gy["2025"], color=NAVY, height=0.65, label="2025年")
    ax.barh(y, gy["2026"], left=gy["2025"], color=GOLD, height=0.65, label="2026年1—11月")
    for i, (_, r) in enumerate(gy.iterrows()):
        ax.text(r["tot"] + 2, i, f"{r['tot']:.1f}", va="center", fontsize=8.5)
    ax.set_yticks(y)
    ax.set_yticklabels(gy.index)
    ax.set_xlabel("含住宅用地成交金额（亿元）")
    ax.set_title("含住宅用地成交金额：武昌、经开、东湖高新区三区合计占全市51%", fontsize=13, fontweight="bold", loc="left")
    ax.legend(loc="lower right", frameon=False)
    save(fig, "06_土地成交金额.png")


# =========================================================
# 07 土地楼面价分布
# =========================================================
def chart07():
    sub = res.dropna(subset=["floor_price", "planned_gfa"]).copy()
    cnt = sub.groupby("district").size()
    keep = cnt[cnt >= 3].index.tolist()
    sub = sub[sub["district"].isin(keep)]
    order = sub.groupby("district")["floor_price"].median().sort_values().index.tolist()
    data = [sub[sub["district"] == d]["floor_price"].values / 10000 for d in order]
    fig, ax = plt.subplots(figsize=(12, 5.8))
    bp = ax.boxplot(data, vert=True, patch_artist=True, widths=0.55, showfliers=False,
                    medianprops=dict(color=RED, lw=1.8))
    for patch in bp["boxes"]:
        patch.set_facecolor("#DCE6F1")
        patch.set_edgecolor(NAVY)
    rng = np.random.default_rng(42)
    for i, arr in enumerate(data):
        xj = rng.normal(i + 1, 0.06, size=len(arr))
        ax.scatter(xj, arr, s=14, color=NAVY, alpha=0.55, zorder=3)
    ax.axhline(8737 / 10000, color=GOLD, ls="--", lw=1.5)
    ax.annotate("091地块楼面价 0.87万元/㎡", xy=(1.4, 0.8737), xytext=(1.0, 1.25), color=GOLD, fontsize=8.5,
                arrowprops=dict(arrowstyle="->", color=GOLD, lw=1.0))
    ax.set_xticks(range(1, len(order) + 1))
    ax.set_xticklabels(order, rotation=30, ha="right")
    ax.set_ylabel("成交楼面价（万元/㎡）")
    ax.set_title("各区域含住宅用地楼面价分布（2025-01至2026-11，有规划建面的地块）", fontsize=13, fontweight="bold", loc="left")
    save(fig, "07_土地楼面价分布.png")


# =========================================================
# 08 房企拿地排名
# =========================================================
def chart08():
    dev = pd.read_csv(ANA / "analysis_land_developer_rank.csv")
    top = dev[dev["developer_group"] != "其他"].head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(10.5, 6.0))
    y = np.arange(len(top))
    ax.barh(y, top["amount_yi"], color=TEAL, height=0.62)
    for i, (_, r) in enumerate(top.iterrows()):
        ax.text(r["amount_yi"] + 1.5, i, f"{r['amount_yi']:.1f}亿元 / {int(r['parcels'])}宗", va="center", fontsize=8.5)
    ax.set_yticks(y)
    ax.set_yticklabels(top["developer_group"])
    ax.set_xlabel("2025年以来含住宅用地拿地金额（亿元）")
    ax.set_xlim(0, 150)
    ax.set_title("房企拿地金额TOP10（集团口径）：地方平台托底，绿城、保利等聚焦核心地块", fontsize=13, fontweight="bold", loc="left")
    other_amt = dev.loc[dev["developer_group"] == "其他", "amount_yi"].sum()
    other_n = int(dev.loc[dev["developer_group"] == "其他", "parcels"].sum())
    ax.text(0.99, 0.03, f"注：另有{other_n}宗、{other_amt:.1f}亿元由未识别集团归属的项目公司取得，未列入排行", transform=ax.transAxes,
            ha="right", fontsize=8, color="#666666")
    save(fig, "08_房企拿地排名.png")


# =========================================================
# 09 土地与住宅市场对比（分面折线）
# =========================================================
def chart09():
    hq = h.copy()
    hq["quarter"] = hq["month"].str[:4] + "Q" + ((hq["month"].str[5:7].astype(int) - 1) // 3 + 1).astype(str)
    hq = hq[hq["quarter"] >= "2025Q1"].groupby(["district", "quarter"])["housing_area"].sum().unstack() / 10000
    lq = res.dropna(subset=["transaction_date"]).copy()
    lq["quarter"] = lq["transaction_date"].dt.year.astype(int).astype(str) + "Q" + lq["transaction_date"].dt.quarter.astype(int).astype(str)
    lq = lq[lq["quarter"].between("2025Q1", "2026Q4")]
    lamt = lq.groupby(["district", "quarter"])["transaction_price"].sum().unstack() / 10000   # 亿元
    steps = ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3", "2026Q4"]

    panels = ["东湖高新区", "汉阳区", "武昌区", "江夏区", "东西湖区", "经济开发区"]
    fig, axes = plt.subplots(2, 3, figsize=(14, 7.2), sharex=True)
    for i, (ax, d) in enumerate(zip(axes.flat, panels)):
        xs = np.arange(len(steps))
        house = [hq.loc[d, s] if (d in hq.index and s in hq.columns) else 0 for s in steps]
        amt = [lamt.loc[d, s] if (d in lamt.index and s in lamt.columns) else 0 for s in steps]
        ax.bar(xs, amt, color=LIGHT, width=0.6, label="含住宅用地成交金额（亿元，柱）")
        ax.set_ylabel("用地成交金额（亿元）", fontsize=8)
        ax2 = ax.twinx()
        ax2.plot(xs, house, color=NAVY, marker="o", ms=4, lw=2, label="商品住房成交面积（万㎡，线）")
        ax2.set_ylabel("住宅成交面积（万㎡）", fontsize=8)
        ax2.grid(False)
        ax.set_title(d, fontsize=11, fontweight="bold", loc="left")
        ax.set_xticks(xs)
        ax.set_xticklabels([s[2:] for s in steps], fontsize=8)
        if i == 0:
            h1, l1 = ax.get_legend_handles_labels()
            h2, l2 = ax2.get_legend_handles_labels()
            ax.legend(h1 + h2, l1 + l2, fontsize=7.5, frameon=False, loc="upper left")
    fig.suptitle("土地与住宅市场对比（季度，分区域）：2026年四季度供地集中放量，光谷成交高增（含3月集中网签）但套均下降", fontsize=13.5, fontweight="bold", x=0.01, ha="left")
    save(fig, "09_土地与住宅市场对比.png")


# =========================================================
# =========================================================
# 10 光谷地块竞品定位（气泡图）
# =========================================================
def chart10():
    df = comp.copy()
    df["price_mid"] = df["avg_price_yuan_m2"].str.extract(r"(\d+(?:\.\d+)?)")[0].astype(float)
    df["area_mid"] = df["area_range_m2"].str.split("-").apply(lambda x: np.mean([float(i) for i in x]))
    df["total_mid"] = df["total_price_range_wan"].apply(
        lambda s: np.mean([float(i) for i in s.replace("约", "").split("-")]))
    fig, ax = plt.subplots(figsize=(11.5, 7.0))
    status_color = {"在售": TEAL, "尾盘（售完）": GRAY, "尾盘（2026-11-27已交房）": GRAY, "售完（尾盘）": GRAY, "在售（热销）": TEAL}
    colors = [status_color.get(s, GOLD) for s in df["sales_status"]]
    ax.scatter(df["price_mid"], df["area_mid"], s=df["total_mid"] * 1.5, c=colors, alpha=0.55, edgecolors="white", linewidths=1.2)
    offsets = {"中建壹品·汉韵公馆": (-20, 10), "香港置地·元庐": (10, -26), "光谷交通招商·天青府": (12, 9),
               "中建壹品·光谷元著": (-6, -24), "城投南山长投·领峯": (0, 15), "深业·翠微谷": (0, 15),
               "中粮·光谷祥云": (0, 17), "光谷·鼎正悦府": (0, 15)}
    for _, r in df.iterrows():
        ax.annotate(r["project_name"], (r["price_mid"], r["area_mid"]),
                    xytext=offsets.get(r["project_name"], (0, 15)), textcoords="offset points", ha="center", fontsize=8.5)
    # 091 地块基准线与假设售价
    ax.axvline(22000, color=RED, ls="--", lw=1.6)
    ax.text(22400, 233, "091地块基准售价假设 22,000元/㎡", color=RED, fontsize=9, va="top")
    ax.scatter([22000], [105], marker="*", s=420, color=RED, zorder=5)
    ax.annotate("P(2026)091号\n楼面价8,737元/㎡\n容积率1.5", (22000, 105), xytext=(18, -22), textcoords="offset points", fontsize=8.5, color=RED)
    ax.set_xlabel("参考均价（元/㎡，2026年11—12月报价）")
    ax.set_ylabel("主力面积区间中值（㎡）")
    ax.set_title("光谷中心城竞品定位：在售主力总价145—415万元，091地块需以低密改善产品承接22,000元/㎡定价", fontsize=13, fontweight="bold", loc="left")
    ax.set_xlim(10500, 30500)
    ax.set_ylim(90, 250)
    ax.legend(handles=[Patch(facecolor=TEAL, alpha=0.6, label="在售"), Patch(facecolor=GRAY, alpha=0.6, label="尾盘/售完"),
                       plt.Line2D([0], [0], marker="*", color="w", markerfacecolor=RED, markersize=16, label="091地块（假设）")],
              loc="upper left", frameon=False, fontsize=8.5)
    ax.text(0.99, 0.02, "气泡大小=总价区间中值（万元）；数据来源：房天下/安居客/吉屋/链家公开报价", transform=ax.transAxes, ha="right", fontsize=7.5, color="#666666")
    save(fig, "10_光谷地块竞品定位.png")


if __name__ == "__main__":
    chart01(); chart02(); chart03(); chart04(); chart05()
    chart06(); chart07(); chart08(); chart09(); chart10()
    print("全部图表已生成至", CHARTS)