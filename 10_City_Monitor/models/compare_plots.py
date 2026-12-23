# -*- coding: utf-8 -*-
"""
models/compare_plots.py
批量读取 config/projects/*.yaml → 逐地块跑 PlotModel → 输出《拿地比选表》与两张图：
  - output/拿地比选表.csv / .xlsx / .md
  - output/charts/plot_compare.png（净利率与 IRR 对比）
  - output/charts/opportunity_map.png（16 区拿地机会地图：需求动能 × 潜在供应比）

用法：python models/compare_plots.py
"""
from __future__ import annotations

import sys
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.patches import Patch
from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "models"))
sys.path.insert(0, str(MODULE_DIR / "reporting"))
sys.path.insert(0, str(MODULE_DIR / "etl"))
from plot_engine import PlotModel  # noqa: E402
import theme  # noqa: E402

PROC = MODULE_DIR / "data" / "processed"
OUT = MODULE_DIR / "output"
CHARTS = OUT / "charts"

COL_MAP = [
    ("id", "地块编号"), ("district", "区域"), ("transaction_date", "成交日期"), ("developer", "竞得方"),
    ("land_area", "土地面积(㎡)"), ("gfa", "计容建面(㎡)"), ("far", "容积率"),
    ("land_price_yi", "成交总价(亿元)"), ("floor_price", "楼面价(元/㎡)"), ("premium_rate", "溢价率(%)"),
    ("wprice", "假设加权售价(元/㎡)"), ("total_rev_yi", "货值(亿元)"),
    ("net_margin", "净利率(%)"), ("net_profit_yi", "净利润(亿元)"),
    ("irr_unlevered", "全投资IRR(%)"), ("irr_equity", "资本金IRR(%)"), ("irr_cash", "现房全投资IRR(%)"),
    ("irr_cash_equity", "现房资本金IRR(%)"), ("topup_cash_yi", "现房追加资本金(亿元)"),
    ("irr_delay", "延迟回款全投资IRR(%)"), ("irr_delay_equity", "延迟回款资本金IRR(%)"), ("topup_delay_yi", "延迟回款追加资本金(亿元)"),
    ("breakeven_price", "保本售价(元/㎡)"), ("price_for_10pct", "10%净利率所需售价(元/㎡)"),
    ("safety_margin_pct", "售价安全垫(%)"), ("max_floor_price", "10%净利率可承受楼面价(元/㎡)"),
    ("land_headroom_pct", "楼面价空间(%)"), ("land_cost_ratio", "地价房价比(%)"),
]


def build_table() -> tuple[pd.DataFrame, list[PlotModel]]:
    models = PlotModel.load_all()
    rows = [m.summary() for m in models]
    full = pd.DataFrame(rows)
    tab = full[[k for k, _ in COL_MAP]].rename(columns={k: v for k, v in COL_MAP})
    return tab, models


def write_xlsx(tab: pd.DataFrame, path: Path, notes: list[str]):
    wb = Workbook()
    ws = wb.active
    ws.title = "拿地比选表"
    navy = "1F3864"; gold = "C9A227"; pale = "F5F7FA"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "武汉含住宅用地拿地比选表（2026 年重点地块 · 模板批处理输出）"
    ws["A1"].font = Font(name="等线", size=14, bold=True, color=navy)
    ws["A2"] = "说明：091 为可研基准参数；132/133/063 的产品与售价为示例假设（待调研校准）。红色字体列 = 关键决策指标。"
    ws["A2"].font = Font(name="等线", size=9, italic=True, color="666666")

    hdr_row = 4
    for j, c in enumerate(tab.columns, 1):
        cell = ws.cell(row=hdr_row, column=j, value=c)
        cell.font = Font(name="等线", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(j)].width = 12 if j > 2 else 16

    key_cols = {"净利率(%)", "全投资IRR(%)", "资本金IRR(%)", "现房全投资IRR(%)", "现房资本金IRR(%)", "售价安全垫(%)", "楼面价空间(%)"}
    pct_cols = ("净利率(%)", "全投资IRR(%)", "资本金IRR(%)", "现房全投资IRR(%)", "现房资本金IRR(%)",
                "延迟回款全投资IRR(%)", "延迟回款资本金IRR(%)", "售价安全垫(%)", "楼面价空间(%)", "溢价率(%)", "地价房价比(%)")
    for i, (_, r) in enumerate(tab.iterrows(), start=hdr_row + 1):
        for j, c in enumerate(tab.columns, 1):
            v = r[c]
            cell = ws.cell(row=i, column=j, value=(float(v) if isinstance(v, (np.floating, float)) and pd.notna(v) else v))
            cell.border = border
            cell.font = Font(name="等线", size=10, bold=(c in key_cols), color=("C00000" if c in key_cols else "000000"))
            cell.alignment = Alignment(horizontal="center" if j > 1 else "left", vertical="center")
            if c in pct_cols:
                cell.number_format = "0.0"
            elif c in ("成交总价(亿元)", "货值(亿元)", "净利润(亿元)"):
                cell.number_format = "0.00"
            elif "追加资本金" in c:
                cell.number_format = "0.00"
            elif c in ("土地面积(㎡)", "计容建面(㎡)", "楼面价(元/㎡)", "假设加权售价(元/㎡)", "保本售价(元/㎡)",
                       "10%净利率所需售价(元/㎡)", "10%净利率可承受楼面价(元/㎡)"):
                cell.number_format = "#,##0"
            elif c == "容积率":
                cell.number_format = "0.00"
            if i % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=pale)
        ws.row_dimensions[i].height = 22
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "B5"

    n = len(tab)
    for col_name in ["净利率(%)", "全投资IRR(%)", "售价安全垫(%)"]:
        j = list(tab.columns).index(col_name) + 1
        rng = f"{get_column_letter(j)}{hdr_row + 1}:{get_column_letter(j)}{hdr_row + n}"
        ws.conditional_formatting.add(rng, ColorScaleRule(start_type="min", start_color="F8696B",
                                                           mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                                           end_type="max", end_color="63BE7B"))

    row0 = hdr_row + n + 2
    ws.cell(row=row0, column=1, value="附注").font = Font(name="等线", size=10, bold=True, color=navy)
    for k, t in enumerate(notes):
        ws.cell(row=row0 + 1 + k, column=1, value=t).font = Font(name="等线", size=9, color="444444")
    wb.save(path)


def chart_compare(tab: pd.DataFrame):
    d = tab.sort_values("净利率(%)")
    fig, ax = plt.subplots(figsize=(10.2, 4.8))
    y = np.arange(len(d))
    ax.barh(y + 0.18, d["净利率(%)"], height=0.36, color=theme.NAVY, label="销售净利率（%，左）")
    ax.barh(y - 0.18, d["全投资IRR(%)"], height=0.36, color=theme.GOLD, label="全投资IRR（%，左）")
    for i, (_, r) in enumerate(d.iterrows()):
        ax.text(r["净利率(%)"] + 0.3, i + 0.2, f"{r['净利率(%)']:.1f}%", va="center", fontsize=8.5)
        ax.text(r["全投资IRR(%)"] + 0.3, i - 0.2, f"{r['全投资IRR(%)']:.1f}%", va="center", fontsize=8.5, color="#7a5c00")
    ax.axvline(10, color=theme.GREEN, ls="--", lw=1, label="10% 净利率参考线")
    ax.set_yticks(y); ax.set_yticklabels(d["地块编号"])
    ax.set_xlabel("%")
    ax.set_xlim(0, max(d["净利率(%)"].max(), d["全投资IRR(%)"].max()) + 4)
    ax.set_title("四宗地拿地比选：同一引擎、同一套假设口径下的净利率与 IRR", fontsize=12, fontweight="bold", loc="left")
    ax.legend(frameon=False, loc="lower right", fontsize=8)
    theme.save(fig, CHARTS / "plot_compare.png")


def opportunity_map():
    sc = pd.read_csv(PROC / "city_scorecard.csv")
    fig, ax = plt.subplots(figsize=(10.4, 6.6))
    colors = {"绿灯": theme.GREEN, "黄灯": theme.GOLD, "红灯": theme.RED}
    x = sc["yoy_2026_pct"].astype(float)
    y = sc["pipeline_ratio"].astype(float)
    size = (sc["sales_2026_wm"].astype(float) / sc["sales_2026_wm"].max()) * 1500 + 60
    ax.scatter(x, y, s=size, c=[colors[r] for r in sc["rating"]], alpha=0.55, edgecolors="white", linewidths=1.2, zorder=3)
    offsets = {
        "东湖高新区": (-62, 26), "江夏区": (10, -22), "江汉区": (10, -4), "武昌区": (12, 4),
        "洪山区": (-16, -26), "汉阳区": (-52, 10), "东西湖区": (-10, 18), "硚口区": (26, 12),
        "黄陂区": (-10, 16), "青山区": (12, 8), "蔡甸区": (-14, 14), "新洲区": (10, -18),
        "汉南区": (10, 2), "江岸区": (10, 2), "长江新区": (10, 2), "经济开发区": (10, 2),
    }
    for _, r in sc.iterrows():
        dx, dy = offsets.get(r["district"], (8, 4))
        ax.annotate(r["district"], (r["yoy_2026_pct"], r["pipeline_ratio"]), xytext=(dx, dy),
                    textcoords="offset points", fontsize=8.5, color="#333333")
    ax.set_ylim(0.15, 110)
    ax.axvline(0, color="#999999", lw=0.8, ls=":")
    ax.axhline(1.0, color="#999999", lw=0.8, ls=":")
    ax.set_yscale("symlog", linthresh=1.0)
    ax.set_yticks([0.2, 0.5, 1, 2, 5, 10, 20, 50])
    ax.set_yticklabels(["0.2", "0.5", "1.0", "2", "5", "10", "20", "50"])
    ax.set_xlabel("需求动能：2026 年 1—11 月商品住房成交面积同比（%）")
    ax.set_ylabel("潜在供应比：2025—26 含住宅用地成交建面 ÷ 2026 成交面积（倍，对数刻度）")
    ax.set_title("武汉 16 区拿地机会地图：右上=高动能+低供应（机会区）；气泡=2026 成交面积；颜色=健康度评分", fontsize=11.5, fontweight="bold", loc="left")
    ax.legend(handles=[Patch(facecolor=theme.GREEN, label="绿灯：积极布局"),
                       Patch(facecolor=theme.GOLD, label="黄灯：择优进入"),
                       Patch(facecolor=theme.RED, label="红灯：谨慎回避")], loc="upper right", frameon=False, fontsize=8.5)
    ax.text(0.01, 0.97, "← 需求收缩　　需求扩张 →", transform=ax.transAxes, fontsize=8, color="#888888")
    theme.save(fig, CHARTS / "opportunity_map.png")


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    CHARTS.mkdir(parents=True, exist_ok=True)
    tab, models = build_table()
    tab.to_csv(OUT / "拿地比选表.csv", index=False, encoding="utf-8-sig")
    notes = [
        "1) 引擎与 06_Financial_Model（091 号 Excel 模型）同口径：收入、净利、净利率、全投资 IRR、资本金 IRR 逐项一致（四舍五入误差 <0.1pp）。",
        "2) 091 号：售价 21,970 元/㎡、建安 4,500 元/㎡ 为可研基准假设（与 06 模型一致）。",
        "3) 132 号：光谷四路以西，与 091 同板块；假设与 091 相同的产品结构与售价（21,970 元/㎡）、建安 4,500。",
        "4) 133 号：关山大道核心，容积率 2.1，按高层产品假设（建安 4,800 元/㎡、加权售价 30,222 元/㎡）。",
        "5) 063 号：光谷步行街片区，容积率 2.16，按高层产品假设（建安 4,800 元/㎡、加权售价 26,824 元/㎡）。",
        "6) 售价安全垫 = （假设售价 − 10% 净利率所需售价）÷ 假设售价；楼面价空间 = 10% 净利率可承受楼面价 ÷ 实际楼面价 − 1；保本售价 / 10% 净利率售价按与 Excel 07 表一致的静态口径（财务费用取基准情景利息合计）。",
        "7) 追加资本金：开发贷额度（项目总投入的 60%）用尽后仍出现的现金流缺口，由股东追加投入补足并计入资本金 IRR（此前版本隐含无成本透支，已修正）；全投资 IRR 不受融资方式影响。",
        "8) 土地数据来自官方成交信息表 / 中国土地市场网成交公示；售价、成本、节奏为教学/可研假设，需以市场调研校准，不构成投资建议。",
    ]
    write_xlsx(tab, OUT / "拿地比选表.xlsx", notes)
    chart_compare(tab)
    opportunity_map()

    # markdown
    L = ["# 拿地比选表（模板批处理：config/projects/*.yaml）", "",
         "| 地块 | 区域 | 成交总价(亿) | 楼面价(元/㎡) | 溢价率 | 假设售价(元/㎡) | 净利率 | 全投资IRR | 资本金IRR | 现房全投资IRR | 现房资本金IRR | 现房追加资本金(亿) | 保本售价 | 10%净利率所需售价 | 售价安全垫 | 可承受楼面价 | 楼面价空间 |",
         "|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|"]
    for _, r in tab.iterrows():
        L.append(f"| {r['地块编号']} | {r['区域']} | {r['成交总价(亿元)']:.2f} | {r['楼面价(元/㎡)']:,.0f} | {r['溢价率(%)']:.1f}% | {r['假设加权售价(元/㎡)']:,.0f} | {r['净利率(%)']:.1f}% | {r['全投资IRR(%)']:.1f}% | {r['资本金IRR(%)']:.1f}% | {r['现房全投资IRR(%)']:.1f}% | {r['现房资本金IRR(%)']:.1f}% | {r['现房追加资本金(亿元)']:.2f} | {r['保本售价(元/㎡)']:,.0f} | {r['10%净利率所需售价(元/㎡)']:,.0f} | {r['售价安全垫(%)']:.1f}% | {r['10%净利率可承受楼面价(元/㎡)']:,.0f} | {r['楼面价空间(%)']:+.1f}% |")
    L += ["", "> 注：" + " ".join(notes[1:7])]
    (OUT / "拿地比选表.md").write_text("\n".join(L), encoding="utf-8")

    print(tab.to_string())


if __name__ == "__main__":
    main()