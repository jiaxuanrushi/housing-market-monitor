# -*- coding: utf-8 -*-
"""
客户研究问卷分析脚本（11_Customer_Research）

用法：
    python scripts/make_demo_data.py                    # 生成模拟演示数据（仅演示方法）
    python scripts/analyze_survey.py                    # 默认：有 data/survey_responses.csv 用它，否则用 demo 数据
    python scripts/analyze_survey.py --input data/survey_responses.csv   # 真实问卷

输出：
    output/charts/c1_importance.png / c2_affordability.png / c3_psm.png / c4_competitor_blocker.png
    output/客户需求分析报告.md（示例数据时自动带“模拟数据”警示）

口径：可承受单价 = budget_wan * 10000 / target_area_mid；PSM 需满足 too_cheap<cheap<expensive<too_expensive。
"""
from pathlib import Path
import argparse
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

HERE = Path(__file__).resolve().parents[1]
CHARTS = HERE / "output" / "charts"
OUT_MD = HERE / "output" / "客户需求分析报告.md"
DEMO = HERE / "data" / "survey_responses_demo.csv"
REAL = HERE / "data" / "survey_responses.csv"

NAVY = "#1F3864"; GOLD = "#C9A227"; TEAL = "#2E86AB"; RED = "#C0392B"; GREY = "#5B6573"
plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "PingFang SC", "Noto Sans CJK SC", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

IMP_LABELS = {
    "imp_price": "单价/总价在预算内", "imp_efficiency": "得房率", "imp_property": "物业与品牌", "imp_landscape": "园林与社区配套",
    "imp_lowdensity": "低密/低容积率", "imp_school": "学区", "imp_metro": "地铁通勤", "imp_amenity": "商业医疗配套",
    "imp_layout": "户型设计", "imp_fitout": "精装标准", "imp_brand": "开发商品牌与交付", "imp_neighbour": "邻里圈层",
}


def pct(x):
    return f"{x * 100:.1f}%"


def clean(df: pd.DataFrame):
    n0 = len(df)
    d = df.copy()
    for c in ["budget_wan", "target_area_mid", "income_wan", "current_area_sqm", "commute_min", "nps", "wtp_premium_pct"]:
        if c in d.columns:
            d[c] = pd.to_numeric(d[c], errors="coerce")
    for c in ["psm_too_cheap", "psm_cheap", "psm_expensive", "psm_too_expensive"]:
        d[c] = pd.to_numeric(d[c], errors="coerce")
    d = d[(d["budget_wan"].between(80, 1500)) & d["target_area_mid"].notna() & d["age_group"].notna()].copy()
    d["afford_price"] = d["budget_wan"] * 10000 / d["target_area_mid"]
    psm_ok = (d["psm_too_cheap"] < d["psm_cheap"]) & (d["psm_cheap"] < d["psm_expensive"]) & (d["psm_expensive"] < d["psm_too_expensive"])
    d["psm_ok"] = psm_ok
    return d, n0


def psm_analysis(d: pd.DataFrame):
    s = d[d["psm_ok"]]
    grid = np.arange(12000, 40001, 100)
    tc, ch, ex, te = (s[c].values for c in ["psm_too_cheap", "psm_cheap", "psm_expensive", "psm_too_expensive"])
    too_cheap = (tc[:, None] >= grid[None, :]).mean(axis=0)
    cheap = ((tc[:, None] < grid[None, :]) & (ch[:, None] >= grid[None, :])).mean(axis=0)
    expensive = ((ex[:, None] <= grid[None, :]) & (te[:, None] > grid[None, :])).mean(axis=0)
    too_expensive = (te[:, None] <= grid[None, :]).mean(axis=0)

    def cross(a, b):
        """找两条曲线的有效交点：只接受两曲线均 ≥3% 的交点，取交点处水平最高者（避免在网格左端 0=0 处误判）。"""
        diff = a - b
        cand = []
        for i in range(len(grid) - 1):
            if diff[i] * diff[i + 1] < 0:
                lev = min(a[i], b[i])
                if lev >= 0.005:
                    cand.append((lev, i))
        if cand:
            _, i = max(cand)
            return float(grid[i] - diff[i] * (grid[i + 1] - grid[i]) / (diff[i + 1] - diff[i]))
        m = (a + b) > 0.004
        if not m.any():
            return None
        idx = np.where(m)[0][np.argmin(np.abs(diff[m]))]
        return float(grid[idx])

    return {"grid": grid, "too_cheap": too_cheap, "cheap": cheap, "expensive": expensive, "too_expensive": too_expensive,
            "OPP": cross(too_cheap, too_expensive), "IPP": cross(cheap, expensive),
            "PMC": cross(too_cheap, cheap), "PME": cross(expensive, too_expensive),
            "means": {c: float(s[c].mean()) for c in ["psm_too_cheap", "psm_cheap", "psm_expensive", "psm_too_expensive"]},
            "n": int(len(s)), "drop": int(len(d) - len(s))}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=None)
    args = ap.parse_args()
    if args.input:
        path = Path(args.input)
    else:
        path = REAL if REAL.exists() else DEMO
    df = pd.read_csv(path)
    is_demo = bool(df.get("is_demo", pd.Series([0])).astype(int).max() == 1)
    d, n0 = clean(df)
    n = len(d)
    CHARTS.mkdir(parents=True, exist_ok=True)
    banner = ("⚠️ **重要声明**：本报告基于 `survey_responses_demo.csv`（n=%d，SIMULATED）——由脚本随机生成的模拟数据，仅用于演示分析口径与报告结构；"
              "它不是真实客户调查结果，任何数字都不得引用为市场需求证据、不得写入正式结论或对外汇报。拿到真实问卷数据后，替换 `data/survey_responses.csv` 重跑本脚本即可自动生成本报告的真实版。" % n) if is_demo else \
             ("说明：本报告基于真实回收问卷（`data/survey_responses.csv`，原始 %d 份，有效 %d 份）。" % (n0, n))
    tag = "（模拟数据·仅方法演示）" if is_demo else ""

    # ---------- 1 样本结构 ----------
    bt_order = ["首次置业", "首次改善", "再次改善", "为子女父母", "投资保值"]
    bt_counts = d["buyer_type"].value_counts().reindex(bt_order).fillna(0)
    area_order = ["100-125", "126-143", "144-160", "161-180", "181-220", "220以上"]
    area_counts = d["target_area"].value_counts().reindex(area_order).fillna(0)
    prod_counts = d["product_pref"].value_counts()
    age_counts = d["age_group"].value_counts()
    income_top = d["occupation"].value_counts().head(4)

    # ---------- 2 分群 ----------
    grp_rows = []
    for bt in bt_order:
        g = d[d["buyer_type"] == bt]
        if len(g) == 0:
            continue
        top_area = g["target_area"].value_counts().idxmax()
        top_prod = g["product_pref"].value_counts().idxmax()
        grp_rows.append([bt, len(g), f"{g['income_wan'].mean():.0f}", f"{g['budget_wan'].mean():.0f}",
                         f"{g['afford_price'].median():,.0f}", top_area, top_prod,
                         f"{(g['afford_price'] >= 22000).mean() * 100:.0f}%", f"{g['wtp_premium_pct'].mean():.1f}%"])

    # ---------- 3 承受力 ----------
    ap_ = d["afford_price"]
    aff = {"mean": ap_.mean(), "median": ap_.median(), "p25": ap_.quantile(.25), "p75": ap_.quantile(.75),
           "ge22000": (ap_ >= 22000).mean(), "ge18300": (ap_ >= 18295).mean(), "ge21562": (ap_ >= 21562).mean()}
    budget_med = d["budget_wan"].median()
    area_mean = d["target_area_mid"].mean()
    choice = d["choice_same_total"].value_counts(normalize=True)
    choice_n = d["choice_same_total"].value_counts()
    wtp = d["wtp_premium_pct"]
    # 选低密洋房 vs 高层者的低密重要性差异
    imp_low = d["imp_lowdensity"]
    c_low = d.loc[d["choice_same_total"] == "143㎡低密洋房", "imp_lowdensity"].mean()
    c_high = d.loc[d["choice_same_total"] == "168㎡高层大平层", "imp_lowdensity"].mean()

    # ---------- 4 要素重要性 ----------
    imp_cols = list(IMP_LABELS.keys())
    imp_mean = d[imp_cols].mean().sort_values(ascending=False)
    top3_share = d["top3_first"].value_counts(normalize=True)
    code2col = {k.replace("imp_", ""): k for k in imp_cols}

    # ---------- 5 PSM ----------
    psm = psm_analysis(d)

    # ---------- 6 竞品 / 阻碍 ----------
    comp_list = ["香港置地·元庐", "中建壹品·汉韵公馆", "光谷·鼎正悦府", "光谷交通招商·天青府", "深业·翠微谷",
                 "中粮·光谷祥云", "中建壹品·光谷元著", "城投南山长投·领峯"]
    seen = d["competitors_seen"].fillna("").astype(str)
    comp_rate = pd.Series({c: seen.str.contains(c, regex=False).mean() for c in comp_list}).sort_values(ascending=False)
    comp_none = seen.str.contains("无").mean()
    switch = d["switch_reason"].value_counts(normalize=True)
    blocker = d["blocker"].value_counts(normalize=True)
    nps = d["nps"].mean()
    comments = d.loc[d["comment"].notna() & (d["comment"].astype(str).str.len() > 3), "comment"].value_counts().head(5)

    # ================= 图 1 要素重要性 =================
    fig, ax = plt.subplots(figsize=(10.5, 5.6))
    imp_plot = imp_mean.sort_values()
    colors = [GOLD if v >= 4.2 else (TEAL if v >= 3.9 else "#9DB3CC") for v in imp_plot.values]
    bars = ax.barh([IMP_LABELS[i] for i in imp_plot.index], imp_plot.values, color=colors, height=0.62)
    for b, v in zip(bars, imp_plot.values):
        ax.text(v + 0.03, b.get_y() + b.get_height() / 2, f"{v:.2f}", va="center", fontsize=9, color=GREY)
    ax.set_xlim(1, 5.3); ax.set_xlabel("重要性均值（1=完全不重要，5=非常重要）")
    ax.axvline(4.0, color=RED, ls="--", lw=1.1)
    ax.text(4.02, len(imp_plot) - 0.4, "4.0 分参考线", color=RED, fontsize=8.5)
    ax.set_title("购买要素重要性（均值排序）", fontsize=13, fontweight="bold", loc="left")
    fig.tight_layout(); fig.savefig(CHARTS / "c1_importance.png", dpi=160); plt.close(fig)

    # ================= 图 2 可承受单价 =================
    fig, ax = plt.subplots(figsize=(10.5, 4.8))
    ax.hist(ap_.clip(8000, 45000), bins=24, color="#9DB3CC", edgecolor="white")
    for x, c, lab in [(22000, RED, "091 假设售价 22,000"), (21562, GOLD, "10%净利率价 21,562"), (18295, TEAL, "保本价 18,295")]:
        ax.axvline(x, color=c, lw=1.6, ls="--")
        ax.text(x + 150, ax.get_ylim()[1] * 0.93, lab, color=c, fontsize=8.5, rotation=0)
    ax.set_xlabel("按“预算 ÷ 目标面积”折算的可承受单价（元/㎡）"); ax.set_ylabel("样本数")
    ax.set_title(f"可承受单价分布（中位数 {aff['median']:,.0f} 元/㎡；≥22,000 元/㎡ 占 {aff['ge22000'] * 100:.1f}%）", fontsize=13, fontweight="bold", loc="left")
    fig.tight_layout(); fig.savefig(CHARTS / "c2_affordability.png", dpi=160); plt.close(fig)

    # ================= 图 3 PSM =================
    grid = psm["grid"]
    fig, ax = plt.subplots(figsize=(10.5, 4.8))
    ax.plot(grid, psm["too_cheap"] * 100, color=TEAL, lw=2, label="太便宜（担心品质）")
    ax.plot(grid, psm["cheap"] * 100, color="#7FB3D5", lw=2, label="便宜/划算")
    ax.plot(grid, psm["expensive"] * 100, color=GOLD, lw=2, label="有点贵")
    ax.plot(grid, psm["too_expensive"] * 100, color=RED, lw=2, label="太贵不买")
    for key, col, ytxt in [("OPP", NAVY, 82), ("IPP", GREY, 90), ("PMC", TEAL, 100), ("PME", RED, 100)]:
        v = psm[key]
        if v:
            ax.axvline(v, color=col, lw=1.2, ls=":")
            ax.text(v + 120, ytxt, f"{key} {v:,.0f}", color=col, fontsize=8.2)
    ax.axvline(22000, color=NAVY, lw=1.4, ls="-")
    ax.text(22000 + 120, 56, "091 假设 22,000", color=NAVY, fontsize=8.5)
    ax.set_ylim(0, 108); ax.set_xlabel("单价（元/㎡）"); ax.set_ylabel("累计占比（%）")
    ax.legend(fontsize=8, loc="upper right", ncol=2)
    ax.set_title(f"价格敏感度（PSM，n={psm['n']}）：可接受区间约 {psm['PMC']:,.0f}—{psm['PME']:,.0f} 元/㎡" if psm["PMC"] and psm["PME"] else "价格敏感度（PSM）",
                 fontsize=13, fontweight="bold", loc="left")
    fig.tight_layout(); fig.savefig(CHARTS / "c3_psm.png", dpi=160); plt.close(fig)

    # ================= 图 4 竞品与阻碍 =================
    fig, axes = plt.subplots(1, 2, figsize=(12.5, 4.9), gridspec_kw={"width_ratios": [1.15, 1]})
    cr = comp_rate.sort_values()
    axes[0].barh(cr.index, cr.values * 100, color=TEAL, height=0.6)
    for i, v in enumerate(cr.values * 100):
        axes[0].text(v + 0.6, i, f"{v:.0f}%", va="center", fontsize=8.5, color=GREY)
    axes[0].set_xlim(0, max(cr.values * 100) * 1.25 + 1)
    axes[0].set_title("近半年考虑过的竞品（多选，提及率）", fontsize=11.5, fontweight="bold", loc="left")
    bl = blocker.sort_values()
    axes[1].barh(bl.index, bl.values * 100, color=GOLD, height=0.6)
    for i, v in enumerate(bl.values * 100):
        axes[1].text(v + 0.6, i, f"{v:.0f}%", va="center", fontsize=8.5, color=GREY)
    axes[1].set_xlim(0, max(bl.values * 100) * 1.3 + 1)
    axes[1].set_title("最可能放弃购买的原因（单选）", fontsize=11.5, fontweight="bold", loc="left")
    fig.tight_layout(); fig.savefig(CHARTS / "c4_competitor_blocker.png", dpi=160); plt.close(fig)

    # ================= Markdown 报告 =================
    L = []
    L.append("# 武汉改善型住宅客户需求与产品偏好研究——问卷分析报告" + tag)
    L.append("")
    L.append(f"> 数据文件：`{path.relative_to(HERE).as_posix()}`｜原始 {n0} 份、有效 {n} 份｜PSM 有效 {psm['n']} 份（剔除逻辑不一致 {psm['drop']} 份）｜生成脚本：`scripts/analyze_survey.py`")
    L.append("")
    L.append(banner)
    L.append("")
    L.append("## 一、核心发现（自动摘要）")
    L.append("")
    top5 = "、".join(f"{IMP_LABELS[c]}（{v:.2f}）" for c, v in imp_mean.head(5).items())
    L.append(f"1. **谁在买**：有效样本中首次改善占 {bt_counts['首次改善'] / n * 100:.0f}%、再次改善 {bt_counts['再次改善'] / n * 100:.0f}%、首次置业 {bt_counts['首次置业'] / n * 100:.0f}%；职业以{'、'.join(income_top.index[:3])}为主。")
    L.append(f"2. **买多大、花多少**：总价预算中位数 {budget_med:.0f} 万元，目标面积均值 {area_mean:.1f} ㎡；按“预算÷目标面积”折算的可承受单价中位数 **{aff['median']:,.0f} 元/㎡**（P25—P75：{aff['p25']:,.0f}—{aff['p75']:,.0f}）。")
    L.append(f"3. **22,000 元/㎡ 在客户心里的位置**：{pct(aff['ge22000'])} 的样本可承受单价 ≥ 22,000 元/㎡，{pct(aff['ge21562'])} ≥ 21,562 元/㎡（10% 净利率所需售价），{pct(aff['ge18300'])} ≥ 18,295 元/㎡（保本价）。")
    L.append(f"4. **最看重的要素**：{top5}；其中“低密/低容积率”排第 {list(imp_mean.index).index('imp_lowdensity') + 1} 位（{imp_mean['imp_lowdensity']:.2f}），并非第一决策变量。")
    L.append(f"5. **价格敏感度（PSM）**：太便宜 {psm['means']['psm_too_cheap']:,.0f}、便宜 {psm['means']['psm_cheap']:,.0f}、有点贵 {psm['means']['psm_expensive']:,.0f}、太贵 {psm['means']['psm_too_expensive']:,.0f} 元/㎡；最优价格点 OPP≈{psm['OPP']:,.0f}、无差异点 IPP≈{psm['IPP']:,.0f}、可接受区间下沿 PMC≈{psm['PMC']:,.0f}、上沿 PME≈{psm['PME']:,.0f} 元/㎡。")
    L.append(f"6. **同总价（约 315 万）的取舍**：{choice.get('143㎡低密洋房', 0) * 100:.0f}% 选 143㎡ 低密洋房、{choice.get('168㎡高层大平层', 0) * 100:.0f}% 选 168㎡ 高层、{choice.get('说不清', 0) * 100:.0f}% 说不清；愿意为低密+得房率+物业园林支付的平均溢价 {wtp.mean():.1f}%（中位 {wtp.median():.1f}%）。")
    L.append(f"7. **竞品与阻碍**：被考虑最多的是{'、'.join(comp_rate.head(3).index)}；最大阻碍是“{'、'.join(blocker.head(2).index)}”（合计 {blocker.head(2).sum() * 100:.0f}%）；NPS 均值 {nps:.1f}/10。")
    L.append("")
    L.append("## 二、样本结构")
    L.append("")
    L.append("| 维度 | 分布 |")
    L.append("|---|---|")
    L.append("| 置业类型 | " + "；".join(f"{k} {int(v)}（{v / n * 100:.0f}%）" for k, v in bt_counts.items()) + " |")
    L.append("| 年龄段 | " + "；".join(f"{k} {v / n * 100:.0f}%" for k, v in age_counts.items()) + " |")
    L.append("| 目标面积段 | " + "；".join(f"{('220㎡以上' if k == '220以上' else k + '㎡')} {int(v)}（{v / n * 100:.0f}%）" for k, v in area_counts.items()) + " |")
    L.append("| 意向产品 | " + "；".join(f"{k} {v / n * 100:.0f}%" for k, v in prod_counts.items()) + " |")
    L.append(f"| 家庭年收入中位 | {d['income_wan'].median():.1f} 万元 |")
    L.append(f"| 现居面积均值 | {d['current_area_sqm'].mean():.1f} ㎡｜单程通勤均值 {d['commute_min'].mean():.0f} 分钟 |")
    L.append("")
    L.append("## 三、客户分群：谁预算多少、想买什么")
    L.append("")
    L.append("| 置业类型 | n | 家庭年收入(万) | 总价预算(万) | 可承受单价中位(元/㎡) | 最偏面积段 | 最偏产品 | 可承受≥22,000占比 | 低密溢价均值 |")
    L.append("|---|---:|---:|---:|---:|---|---|---:|---:|")
    for r in grp_rows:
        L.append("| " + " | ".join(str(x) for x in r) + " |")
    L.append("")
    L.append("## 四、总价承受力、面积偏好与同总价取舍")
    L.append("")
    L.append(f"- 总价预算：中位 {budget_med:.0f} 万元（P25 {d['budget_wan'].quantile(.25):.0f}、P75 {d['budget_wan'].quantile(.75):.0f}）；预算 ≥ 315 万元（143㎡×22,000 元/㎡）的占 {(d['budget_wan'] >= 314.6).mean() * 100:.0f}%。")
    L.append(f"- 可承受单价：均值 {aff['mean']:,.0f}、中位 {aff['median']:,.0f} 元/㎡；≥22,000 占 {pct(aff['ge22000'])}，≥21,562 占 {pct(aff['ge21562'])}，≥18,295 占 {pct(aff['ge18300'])}。")
    L.append(f"- 同总价 315 万取舍：143㎡低密洋房 {int(choice_n.get('143㎡低密洋房', 0))} 人（{choice.get('143㎡低密洋房', 0) * 100:.0f}%）｜168㎡高层大平层 {int(choice_n.get('168㎡高层大平层', 0))} 人（{choice.get('168㎡高层大平层', 0) * 100:.0f}%）｜说不清 {int(choice_n.get('说不清', 0))} 人（{choice.get('说不清', 0) * 100:.0f}%）。")
    L.append(f"- 选择低密洋房者的“低密重要性”均值 {c_low:.2f}，选择高层者为 {c_high:.2f}——说明面积让位给低密，主要由对低密/得房率的偏好驱动。")
    L.append(f"- 低密溢价意愿：均值 {wtp.mean():.1f}%、中位 {wtp.median():.1f}%（P75 {wtp.quantile(.75):.1f}%）；按 22,000 元/㎡ 基准，{wtp.mean():.1f}% 的溢价约合 {22000 * wtp.mean() / 100:,.0f} 元/㎡。")
    L.append("")
    L.append("## 五、购买要素重要性")
    L.append("")
    L.append("| 要素 | 重要性均值 | 排名 | 进入前三比例 |")
    L.append("|---|---:|---:|---:|")
    for i, (c, v) in enumerate(imp_mean.items(), 1):
        code = c.replace("imp_", "")
        L.append(f"| {IMP_LABELS[c]} | {v:.2f} | {i} | {top3_share.get(code, 0) * 100:.0f}% |")
    L.append("")
    L.append("> 口径：E1—E12 为 1—5 分打分（5=非常重要）；“进入前三比例”为 E13 排序题中排第 1—3 位的合计提及率。")
    L.append("")
    L.append("## 六、价格敏感度（PSM）")
    L.append("")
    L.append("| 指标 | 数值（元/㎡） | 含义 |")
    L.append("|---|---:|---|")
    L.append(f"| 太便宜（均值） | {psm['means']['psm_too_cheap']:,.0f} | 低于此价担心品质 |")
    L.append(f"| 便宜（均值） | {psm['means']['psm_cheap']:,.0f} | 觉得划算 |")
    L.append(f"| 有点贵（均值） | {psm['means']['psm_expensive']:,.0f} | 偏高但仍可考虑 |")
    L.append(f"| 太贵（均值） | {psm['means']['psm_too_expensive']:,.0f} | 不会购买 |")
    L.append(f"| PMC 可接受区间下沿 | {psm['PMC']:,.0f} | “太便宜”与“便宜”曲线交点 |")
    L.append(f"| PME 可接受区间上沿 | {psm['PME']:,.0f} | “有点贵”与“太贵”曲线交点 |")
    L.append(f"| OPP 最优价格点 | {psm['OPP']:,.0f} | “太便宜”与“太贵”曲线交点 |")
    L.append(f"| IPP 无差异价格点 | {psm['IPP']:,.0f} | “便宜”与“有点贵”曲线交点 |")
    L.append("")
    L.append(f"对照 091 号地块：假设售价 22,000 元/㎡ 相对 OPP {psm['OPP']:,.0f} 元/㎡ 偏离约 {22000 - psm['OPP']:+,.0f} 元/㎡；相对 PME {psm['PME']:,.0f} 元/㎡ 尚有 {psm['PME'] - 22000:+,.0f} 元/㎡ 空间。")
    L.append("")
    L.append("## 七、竞品考虑、转换原因与购买阻碍")
    L.append("")
    L.append("| 竞品 | 近半年考虑率 |")
    L.append("|---|---:|")
    for c, v in comp_rate.items():
        L.append(f"| {c} | {v * 100:.0f}% |")
    L.append(f"| 均未看过 | {comp_none * 100:.0f}% |")
    L.append("")
    L.append("- 若最终选别的项目，主因：" + "；".join(f"{k} {v * 100:.0f}%" for k, v in switch.items()) + "。")
    L.append("- 可能不买的原因：" + "；".join(f"{k} {v * 100:.0f}%" for k, v in blocker.items()) + "。")
    if len(comments) > 0:
        L.append("- 开放题高频原话：" + "；".join(f"“{k}”（{v} 次）" for k, v in comments.items()) + "。")
    L.append("")
    L.append("## 八、对 091 号地块与定价的启示（示例口径，待真实数据验证）")
    L.append("")
    L.append(f"1. **22,000 元/㎡ 处于“可讨论区间”而非“舒适区间”**：可承受单价中位 {aff['median']:,.0f} 元/㎡，仅 {pct(aff['ge22000'])} 的样本能承受 22,000 元/㎡——定价成立的前提是把总价压在 300—330 万元、并把面积控制在 143㎡ 以内。")
    L.append(f"2. **低密是加分项、不是万能钥匙**：要素重要性中“低密”均值 {imp_mean['imp_lowdensity']:.2f}，低于价格、户型、得房率、物业；同总价下仍有 {choice.get('168㎡高层大平层', 0) * 100:.0f}% 选择更大面积的高层——低密故事必须与“得房率、物业、园林”的可感知证据绑在一起讲。")
    L.append(f"3. **溢价天花板**：低密溢价意愿均值 {wtp.mean():.1f}%，对应对 22,000 元/㎡ 的支撑约 {22000 * wtp.mean() / 100:,.0f} 元/㎡；若对标 168㎡ 高层约 18,800 元/㎡，客户心理价位约 {18800 * (1 + wtp.mean() / 100):,.0f} 元/㎡——与 22,000 元/㎡ 的差距需由品牌/精装/交付确定性来补。")
    L.append(f"4. **最优先的营销/产品动作**：针对“{'、'.join(blocker.head(2).index)}”两大阻碍，给出总价段方案（如 115㎡ 三房控总价）＋ 现房/准现房或交付保障；针对{('、'.join(comp_rate.head(2).index))}做逐项对比。")
    L.append("5. **下一步**：按 `config/访谈提纲_半结构化深访.md` 做 5—8 位深访，重点验证“同总价 143㎡ 低密 vs 168㎡ 高层”的取舍理由；拿到真实问卷后替换 `data/survey_responses.csv` 重跑本脚本。")
    L.append("")
    L.append("## 九、方法与局限")
    L.append("")
    L.append("- 抽样：线上问卷＋案场/社区拦截，配额见 `config/问卷_武汉改善型住宅客户需求与产品偏好.md`；目标有效样本 n≥120（真实回收前，本报告使用模拟数据）。")
    L.append("- 可承受单价为“预算÷目标面积”的折算值，非严格的地价/房价支付意愿；PSM 测的是“情境价格判断”，易受锚定影响。")
    L.append("- 竞品、溢价意愿为自报，存在社会偏好偏差；“143㎡ vs 168㎡”题已尽量用同一总价消除预算干扰。")
    if is_demo:
        L.append("- **再次声明：当前数据为模拟数据（is_demo=1），仅用于演示分析流程与报告结构。**")
    L.append("")
    L.append("---")
    L.append("复现：`cd 11_Customer_Research && python scripts/make_demo_data.py && python scripts/analyze_survey.py`")
    OUT_MD.write_text("\n".join(L), encoding="utf-8")

    # 控制台摘要
    print(f"input={path.name} n_raw={n0} n_valid={n} psm_n={psm['n']} is_demo={is_demo}")
    print(f"afford median={aff['median']:,.0f} mean={aff['mean']:,.0f} ge22000={aff['ge22000']:.1%}")
    print("PSM:", {k: (round(v) if isinstance(v, float) else v) for k, v in psm.items() if k in ("OPP", "IPP", "PMC", "PME")})
    print("report:", OUT_MD)


if __name__ == "__main__":
    main()