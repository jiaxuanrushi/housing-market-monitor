# -*- coding: utf-8 -*-
"""
reporting/build_quarter_ppt.py
武汉房地产市场季度研判（2026Q4）——18 页 PPT + PDF（样式沿用 04_Python/10_build_ppt.py）
全部数据来自 10_City_Monitor/data/processed 与 output，换季度重跑即可更新。

用法：python reporting/build_quarter_ppt.py
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
from common import load_sources, rel  # noqa: E402

PROC = MODULE_DIR / "data" / "processed"
OUT = MODULE_DIR / "output"
Q = OUT / "charts"
REPORT = MODULE_DIR.parent / "08_Report"
REPORT.mkdir(exist_ok=True)

# ---------------- 配色（沿用主项目） ----------------
NAVY = RGBColor(0x1F, 0x38, 0x64)
TEAL = RGBColor(0x2E, 0x86, 0xAB)
GOLD = RGBColor(0xC9, 0xA2, 0x27)
RED = RGBColor(0xC0, 0x39, 0x2B)
GREEN = RGBColor(0x1E, 0x84, 0x49)
GREY = RGBColor(0x40, 0x40, 0x40)
MIDGREY = RGBColor(0x7F, 0x7F, 0x7F)
LIGHT = RGBColor(0xEE, 0xF2, 0xF7)
PALE = RGBColor(0xF5, 0xF7, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT_CN = "Microsoft YaHei"
SW, SH = 13.333, 7.5
TOTAL_PAGES = 18

# ---------------- 数据上下文 ----------------
cfg = load_sources()
LATEST = cfg["city"]["latest"]
city = pd.read_csv(PROC / "city_monthly_indicators.csv", dtype={"month": str}).set_index("month")
sc = pd.read_csv(PROC / "city_scorecard.csv")
ev = pd.read_csv(PROC / "macro_event_study.csv")
corr = pd.read_csv(PROC / "macro_correlation.csv")
reg = pd.read_csv(PROC / "macro_regression.csv")
reg_sum = pd.read_csv(PROC / "macro_regression_summary.csv")
scen = pd.read_csv(PROC / "macro_scenarios.csv")
plots = pd.read_csv(OUT / "拿地比选表.csv")
nat = pd.read_csv(PROC / "macro_national_monthly.csv").sort_values("period").reset_index(drop=True)
ann = pd.read_csv(PROC / "macro_wuhan_annual.csv").sort_values("year").set_index("year")
lpr = pd.read_csv(PROC / "macro_lpr.csv")

last = city.loc[LATEST]
prev_m = str(pd.Period(LATEST, freq="M") - 1)
ytd_26 = city.loc["2026-01":LATEST, "housing_area_wm"].sum()
ytd_25 = city.loc["2025-01":"2025-11", "housing_area_wm"].sum()
ytd_yoy = (ytd_26 / ytd_25 - 1) * 100
land26 = city.loc["2026-01":LATEST]
land25 = city.loc["2025-01":"2025-12"]
land25_ytd = city.loc["2025-01":"2025-11"]   # 同期口径：与 2026-01~11 可比
n26 = nat.iloc[-1]
n25y = nat.loc[nat["period"] == "2025-12"].iloc[0]
land_all_2025 = 671.27  # 全市土地成交总价（含非住宅，由 02_Clean_Data 汇总，亿元）
budget_2025 = float(ann.loc[2025, "general_budget_revenue_yi"])
land_fiscal = land_all_2025 / budget_2025 * 100
sc_green = sc[sc["rating"] == "绿灯"]; sc_red = sc[sc["rating"] == "红灯"]; sc_yellow = sc[sc["rating"] == "黄灯"]
c0 = reg[(reg["model"] == "A 单变量")].set_index("variable")
alpha, beta = float(c0.loc["截距", "coef"]), float(c0.loc["全国销售面积同比", "coef"])
r2A = float(reg_sum.loc[reg_sum["model"] == "A 单变量", "r2"].iloc[0])
r2B = float(reg_sum.loc[reg_sum["model"] == "B 加价格", "r2"].iloc[0])
corr_nat0 = float(corr[(corr["col"] == "national_sales_yoy") & (corr["lag"] == 0)]["corr"].iloc[0])
corr_sec0 = float(corr[(corr["col"] == "second_price_yoy") & (corr["lag"] == 0)]["corr"].iloc[0])

# ---------------- PowerPoint 基础工具 ----------------
prs = Presentation()
prs.slide_width = Inches(SW)
prs.slide_height = Inches(SH)
BLANK = prs.slide_layouts[6]
_page = [0]


def _set_run_font(run, size=12, bold=False, color=GREY, name=FONT_CN, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def tb(slide, x, y, w, h, text="", size=12, bold=False, color=GREY, align=PP_ALIGN.LEFT,
       anchor=MSO_ANCHOR.TOP, line_spacing=1.15, name=FONT_CN):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.03)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = anchor
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run(); r.text = line
        _set_run_font(r, size=size, bold=bold, color=color, name=name)
    return box


def rect(slide, x, y, w, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(0.75)
    sp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        sp.adjustments[0] = radius
    return sp


def add_footer(s, source=None):
    rect(s, 0.55, 7.08, 12.23, 0.008, fill=RGBColor(0xD0, 0xD7, 0xE0))
    src = source or "数据来源：武汉市住房和城市更新局、武汉市自然资源和城乡建设局、国家统计局、中国人民银行、武汉市统计局；10_City_Monitor 自动生成"
    tb(s, 0.55, 7.12, 10.8, 0.26, src, size=7.5, color=MIDGREY)
    tb(s, 11.9, 7.12, 0.9, 0.26, f"{_page[0]:02d} / {TOTAL_PAGES:02d}", size=8, color=MIDGREY, align=PP_ALIGN.RIGHT)


def new_slide(kicker, title, page=True):
    s = prs.slides.add_slide(BLANK)
    _page[0] += 1
    rect(s, 0, 0, SW, 0.10, fill=NAVY)
    rect(s, 0, 0.10, 2.0, 0.04, fill=GOLD)
    tb(s, 0.55, 0.30, 8.0, 0.30, kicker, size=11, bold=True, color=TEAL)
    n = len(title)
    size = 21 if n <= 30 else (19.5 if n <= 38 else (18 if n <= 46 else 17))
    tb(s, 0.55, 0.56, 12.2, 0.88, title, size=size, bold=True, color=NAVY, line_spacing=1.04)
    rect(s, 0.55, 1.47, 12.23, 0.012, fill=RGBColor(0xD9, 0xE2, 0xF3))
    return s


def bullets(slide, x, y, w, h, items, size=12.5, color=GREY, lead_color=NAVY, marker="▪  ",
            marker_color=GOLD, space_after=7, line_spacing=1.14):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.03)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        rm = p.add_run(); rm.text = marker
        _set_run_font(rm, size=size, bold=True, color=marker_color)
        if isinstance(it, tuple):
            lead, rest = it
            r1 = p.add_run(); r1.text = lead; _set_run_font(r1, size=size, bold=True, color=lead_color)
            r2 = p.add_run(); r2.text = rest; _set_run_font(r2, size=size, bold=False, color=color)
        else:
            r = p.add_run(); r.text = it; _set_run_font(r, size=size, bold=False, color=color)
    return box


def picture_fit(slide, path, x, y, w, h, align="center"):
    img = Image.open(path)
    iw, ih = img.size
    scale = min(w / iw, h / ih)
    nw, nh = iw * scale, ih * scale
    nx = x + (w - nw) / 2 if align == "center" else (x if align == "left" else x + (w - nw))
    ny = y + (h - nh) / 2
    slide.shapes.add_picture(str(path), Inches(nx), Inches(ny), Inches(nw), Inches(nh))
    return nx, ny, nw, nh


def kpi_card(slide, x, y, w, h, value, label, sub=None, value_color=NAVY, fill=LIGHT):
    rect(slide, x, y, w, h, fill=fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    rect(slide, x, y, 0.07, h, fill=GOLD)
    vsize = 20 if ("→" not in value and len(value) <= 11) else 15.5
    tb(slide, x + 0.15, y + 0.06, w - 0.2, h * 0.5, value, size=vsize, bold=True, color=value_color)
    tb(slide, x + 0.15, y + h * 0.52, w - 0.2, h * 0.3, label, size=9.5, color=MIDGREY)
    if sub:
        tb(slide, x + 0.15, y + h * 0.76, w - 0.2, h * 0.22, sub, size=8, color=MIDGREY)


def add_table(slide, x, y, w, h, data, col_widths=None, header_fill=NAVY, font_size=10,
              header_size=10, first_col_bold=True, row_height=None, align_center_cols=None,
              highlight_rows=None, highlight_fill=RGBColor(0xFF, 0xF2, 0xCC)):
    rows, cols = len(data), len(data[0])
    gt = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h))
    table = gt.table
    if col_widths:
        tot = sum(col_widths)
        for i, cw in enumerate(col_widths):
            table.columns[i].width = Inches(w * cw / tot)
    if row_height:
        for r in range(rows):
            table.rows[r].height = Inches(row_height)
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.margin_left = cell.margin_right = Inches(0.05)
            cell.margin_top = cell.margin_bottom = Inches(0.025)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (c > 0 and (align_center_cols is None or c in align_center_cols)) else PP_ALIGN.LEFT
            run = p.add_run(); run.text = str(data[r][c])
            if r == 0:
                _set_run_font(run, size=header_size, bold=True, color=WHITE)
                cell.fill.solid(); cell.fill.fore_color.rgb = header_fill
            else:
                bold = (c == 0 and first_col_bold) or bool(highlight_rows and r in highlight_rows)
                _set_run_font(run, size=font_size, bold=bold, color=GREY)
                cell.fill.solid()
                cell.fill.fore_color.rgb = highlight_fill if (highlight_rows and r in highlight_rows) else (WHITE if r % 2 else PALE)
    return table


# =====================================================================
# 幻灯片
# =====================================================================
def s01():
    s = prs.slides.add_slide(BLANK); _page[0] += 1
    rect(s, 0, 0, SW, SH, fill=NAVY)
    rect(s, 0, 0, 0.22, SH, fill=GOLD)
    rect(s, 9.9, 0, 3.43, SH, fill=RGBColor(0x17, 0x2B, 0x4D))
    tb(s, 0.9, 1.2, 8.6, 0.4, "WUHAN HOUSING MARKET QUARTERLY ｜ 城市行情监测体系", size=13, bold=True, color=GOLD)
    tb(s, 0.9, 1.9, 8.9, 1.9, "武汉房地产市场季度研判\n（2026Q4）", size=40, bold=True, color=WHITE, line_spacing=1.12)
    rect(s, 0.92, 3.72, 1.6, 0.06, fill=GOLD)
    tb(s, 0.9, 3.95, 8.8, 0.6, "—— 宏观周期、政策事件、区域评分卡与拿地机会", size=19, color=RGBColor(0xC9, 0xD6, 0xE8))
    tb(s, 0.9, 5.45, 8.6, 0.4, "数据截至 2026 年 11 月｜生成时间：2026 年 12 月｜10_City_Monitor 自动生成", size=12.5, color=RGBColor(0xB4, 0xC2, 0xD6))
    tb(s, 0.9, 5.92, 8.6, 0.4, "配置驱动 ETL · 统一 SQLite 数仓 · 指标长表 fact_metrics · 数据契约校验 · 情境化模板", size=11, color=RGBColor(0x8F, 0xA3, 0xBF))
    tb(s, 10.25, 1.35, 2.8, 0.35, "报告框架", size=12, bold=True, color=GOLD)
    items = ["宏观周期：全国与武汉", "货币、政策与事件研究", "供需与价格", "区域评分卡（16区）", "土地、供应与情景", "拿地机会地图与比选"]
    for i, it in enumerate(items):
        yy = 1.85 + i * 0.66
        tb(s, 10.25, yy, 0.35, 0.3, f"0{i+1}", size=11, bold=True, color=GOLD)
        tb(s, 10.68, yy, 2.5, 0.3, it, size=11, color=WHITE)
        if i < len(items) - 1:
            rect(s, 10.26, yy + 0.44, 2.7, 0.008, fill=RGBColor(0x3A, 0x50, 0x75))


def s02():
    s = new_slide("EXECUTIVE SUMMARY · 核心结论", "核心结论：全国磨底、武汉韧性；总量弱平衡下的“一超多强”，拿地须以销定价")
    items = [
        ("① 全国仍在磨底，武汉相对韧性。",
         f"2026年1—11月全国新建商品房销售面积 {n26['sales_area_yoy']:.1f}%、开发投资 {n26['invest_yoy']:.1f}%；同期武汉商品住房成交 {ytd_26:,.1f} 万㎡、同比 {ytd_yoy:+.1f}%，新房价格同比 {last['new_price_yoy'] - 100:+.1f}%，跌幅显著小于全国。"),
        ("② 成交“前高后低”，11月单月同比 −41.5%。",
         f"3月集中网签 148.8 万㎡（+47.7%）后逐月回落，10—11月单月同比 {city.loc['2026-10', 'housing_area_yoy']:+.1f}% / {last['housing_area_yoy']:+.1f}%：2025年同期高基数（113—114 万㎡）叠加“8·28”现房销售新政后取证节奏变化。"),
        ("③ 区域“一超多强”：东湖高新区一家独大，但放量含集中网签。",
         "东湖高新区 1—11月成交 190.8 万㎡（+225.0%）、份额 20.3%（+14.3pp）；其中 3 月单月集中网签 4,046 套（占其 25.4%）、套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡——不能读作“改善需求旺盛”；江汉 +148.8%、江夏 +85.4%、武昌 +27.1%；蔡甸 −73.2%、青山 −62.4%、新洲 −60.2%。"),
        ("④ 土地“整体底价、核心高溢价”。",
         f"2026年1—11月含住宅用地成交 {int(land26['land_res_count'].sum())} 宗、{land26['land_res_amount_yi'].sum():.1f} 亿元，溢价宗数占比 {land26['land_premium_count'].sum() / land26['land_res_count'].sum() * 100:.1f}%（2025年同期 {land25_ytd['land_premium_count'].sum() / land25_ytd['land_res_count'].sum() * 100:.1f}%，{int(land25_ytd['land_premium_count'].sum())}/{int(land25_ytd['land_res_count'].sum())} 宗）；133号 62.27% 溢价、楼面价 16,504 元/㎡，132号 7,405 元/㎡。"),
        ("⑤ 宏观弹性与情景：地价已贴“以销定价”上限。",
         f"武汉成交累计同比 ≈ {alpha:.1f} + {beta:.2f} × 全国销售同比（R²={r2A:.2f}）；基准（全国 −12%）→ 2027年武汉 {scen.loc[scen['scenario'] == '基准', 'wh_sales_yoy_model'].iloc[0]:+.1f}%、1,021 万㎡；地价房价比 40% 反推光谷可承受楼面价 8,800 元/㎡，091 成交 8,737 元/㎡已贴近上限。"),
    ]
    y = 1.62
    for i, (lead, rest) in enumerate(items):
        rect(s, 0.55, y, 12.23, 0.94, fill=PALE if i % 2 == 0 else WHITE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, 0.55, y, 0.07, 0.94, fill=GOLD if i % 2 == 0 else TEAL)
        box = s.shapes.add_textbox(Inches(0.78), Inches(y + 0.07), Inches(11.85), Inches(0.82))
        tf = box.text_frame; tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.03); tf.margin_top = tf.margin_bottom = Inches(0.02)
        p = tf.paragraphs[0]; p.line_spacing = 1.12
        r1 = p.add_run(); r1.text = lead; _set_run_font(r1, size=12.5, bold=True, color=NAVY)
        r2 = p.add_run(); r2.text = rest; _set_run_font(r2, size=11.5, bold=False, color=GREY)
        y += 1.02


def s03():
    s = new_slide("01 宏观周期 · 全国", f"全国房地产开发：1—11月投资 {n26['invest_yoy']:.1f}%、新开工 {n26['new_start_yoy']:.1f}%、销售 {n26['sales_area_yoy']:.1f}%，仍处深度调整")
    picture_fit(s, Q / "q_national.png", 0.55, 1.62, 8.35, 4.5, align="left")
    kpi_card(s, 9.1, 1.62, 1.8, 1.12, f"{n26['invest_yi'] / 1e4:.2f}万亿", "房地产开发投资·1—11月", f"同比 {n26['invest_yoy']:.1f}%")
    kpi_card(s, 11.05, 1.62, 1.8, 1.12, f"{n26['sales_area_wm'] / 1e4:.2f}亿㎡", "新建商品房销售面积", f"同比 {n26['sales_area_yoy']:.1f}%")
    kpi_card(s, 9.1, 2.86, 1.8, 1.12, f"{n26['sales_amt_yi'] / 1e4:.2f}万亿", "新建商品房销售额", f"同比 {n26['sales_amt_yoy']:.1f}%")
    kpi_card(s, 11.05, 2.86, 1.8, 1.12, f"{n26['new_start_wm'] / 1e4:.2f}亿㎡", "房屋新开工面积", f"同比 {n26['new_start_yoy']:.1f}%")
    bullets(s, 0.55, 6.2, 12.25, 0.85, [
        (f"节奏：", f"2025 全年销售 {n25y['sales_area_yoy']:.1f}%，2026 年 1—11 月降幅扩大至 {n26['sales_area_yoy']:.1f}%；投资端（{n26['invest_yoy']:.1f}%）下滑深于销售端，新开工（{n26['new_start_yoy']:.1f}%）更深——供给端出清快于需求端。"),
    ], size=10.5, space_after=3)
    add_footer(s, "数据来源：国家统计局《2026年1—11月份全国房地产市场基本情况》（2026-12-15）；累计值、累计同比")


def s04():
    s = new_slide("01 宏观周期 · 全国库存与资金", "11月末全国待售 7.40 亿㎡（同比 −1.8%）边际改善，但到位资金 −22.5%，房企资金链仍紧")
    picture_fit(s, Q / "q_national_inventory.png", 0.55, 1.65, 7.9, 3.85, align="left")
    bullets(s, 8.65, 1.75, 4.15, 3.7, [
        ("库存边际改善：", f"11月末商品房待售 {n26['inventory_wm'] / 1e4:.2f} 亿㎡（{n26['inventory_yoy']:+.1f}%），住宅 {n26['resi_inventory_wm'] / 1e4:.2f} 亿㎡（{n26['resi_inventory_yoy']:+.1f}%）。"),
        ("资金链仍紧：", f"到位资金 {n26['funding_yi']:,.0f} 亿元（{n26['funding_yoy']:.1f}%），国内贷款 −34.6%、自筹 −22.7%、定金及预收款 −15.4%、按揭 −23.2%。"),
        ("二手房分流：", f"1—11月二手房网签 {n26['secondhand_area_wm'] / 1e4:.2f} 亿㎡（{n26['secondhand_area_yoy']:+.1f}%），“以价换量”持续分流新房需求。"),
        ("区域分化：", f"中部地区 1—11月新建商品房销售面积 {n26['central_sales_area_wm']:,.0f} 万㎡（{n26['central_sales_area_yoy']:+.1f}%），降幅略大于全国（{n26['sales_area_yoy']:.1f}%）。"),
    ], size=11.2, space_after=9)
    rect(s, 0.55, 6.1, 12.25, 0.82, fill=LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    rect(s, 0.55, 6.1, 0.07, 0.82, fill=GOLD)
    tb(s, 0.78, 6.18, 11.9, 0.68, "判断：供给端（新开工 −24.8%）收缩快于需求端（销售 −14.6%），中期利好供需再平衡；但短期 7.4 亿㎡ 库存仍需“以价换量”消化，价格企稳尚需时日。", size=10.5, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    add_footer(s, "数据来源：国家统计局《2026年1—11月份全国房地产市场基本情况》表1、表3；库存为期末待售面积")


def s05():
    s = new_slide("02 货币与利率", "5Y LPR 3.5% 连续 19 期未动：利率已非边际变量，武汉成交韧性来自产业与人口")
    picture_fit(s, Q / "d3_macro_link.png", 0.55, 1.62, 8.5, 3.65, align="left")
    lpr_cnt = int(((lpr["period"] >= "2025-06") & (lpr["period"] <= "2026-12")).sum())
    bullets(s, 0.55, 5.45, 12.25, 1.55, [
        ("利率：", f"1年期 LPR 3.0%、5年期以上 3.5%——2025-05-20 各下调 10bp 后已连续 {lpr_cnt} 期持平（至 2026-12 报价）；降准降息等总量工具进入观察期。"),
        ("相关性：", f"武汉成交累计同比与全国销售面积累计同比相关系数 r = {corr_nat0:+.2f}（同步，lag0）；与武汉二手房价同比 r = {corr_sec0:+.2f}；与 5Y LPR 水平在样本内相关性弱（LPR 仅变动 1 次）。"),
        ("含义：", "全国 −14.6% vs 武汉 −3.9%，约 10.7 个百分点的“韧性差”来自光谷产业与人口净流入——这是武汉楼市相对全国的核心 α。"),
    ], size=11.0, space_after=6)
    add_footer(s, "数据来源：中国人民银行 LPR 公告（2024-12—2026-12）；国家统计局；武汉市住房和城市更新局")


def s06():
    s = new_slide("03 武汉基本面", "武汉基本面：GDP 与收入稳增、人口连年净流入，但房地产开发投资已连续三年负增长")
    picture_fit(s, Q / "q_annual.png", 0.55, 1.62, 12.25, 3.55, align="center")
    bullets(s, 0.55, 5.3, 12.25, 1.65, [
        ("2025 年：", f"GDP {ann.loc[2025, 'gdp_yi']:,.0f} 亿元（+{ann.loc[2025, 'gdp_growth_pct']:.1f}%），三次产业结构 {ann.loc[2025, 'industry_structure']}；年末常住人口 {ann.loc[2025, 'population_wan']:,.2f} 万、城镇化率 {ann.loc[2025, 'urbanization_pct']:.1f}%；居民人均可支配收入 {ann.loc[2025, 'income_yuan']:,.0f} 元（+{ann.loc[2025, 'income_growth_pct']:.1f}%）。"),
        ("地产投资：", f"2025 年房地产开发投资 {ann.loc[2025, 're_invest_growth_pct']:+.1f}%（住宅 {ann.loc[2025, 're_invest_resi_growth_pct']:+.1f}%），新开工 {ann.loc[2025, 'new_start_wm']:,.0f} 万㎡（+{ann.loc[2025, 'new_start_growth_pct']:.1f}%）；2026 年前三季度开发投资 {('−12.5%')}、GDP {('16,714 亿元 +5.6%')}、居民收入 {('48,538 元 +5.3%')}。"),
        ("土地财政：", f"2025 年全市土地成交总价约 {land_all_2025:.0f} 亿元，相当于一般公共预算收入（{budget_2025:,.0f} 亿元）的 {land_fiscal:.0f}%——对土地收入的依赖，决定了政策有较强“稳地价、稳预期”动力。"),
    ], size=10.6, space_after=5)
    add_footer(s, "数据来源：武汉市统计局《2025年武汉市国民经济和社会发展统计公报》（2026-04-08）、《2026年前三季度武汉市经济运行情况》（2026-10-23）；土地成交为 02_Clean_Data 汇总")


def s07():
    s = new_slide("04 政策与事件研究", "政策事件研究：中央定调与 LPR 下调效果递减，“8·28”现房销售新政后短期成交脉冲 −39.5pp")
    # 左：事件表
    data = [["日期", "事件", "类别"],
            ["2024-09-26", "中央政治局会议首提“促进房地产市场止跌回稳”", "中央"],
            ["2025-05-20", "5年期以上 LPR 下调 10bp 至 3.5%", "货币"],
            ["2026-08-28", "武汉《关于完善商品住房销售制度的通知》", "地方"],
            ["2026-09-11", "新政后首场土拍：8 宗全部成交、23.41 亿元", "土地"],
            ["2026-09-30", "武汉《实施意见》：新出让土地优先现房销售", "地方"],
            ["2026-10-16", "光谷 091 号 7 家 66 轮、溢价 33.14%", "土地"]]
    add_table(s, 0.55, 1.62, 6.6, 2.75, data, col_widths=[1.15, 4.25, 0.7], font_size=8.6, header_size=9, row_height=0.3)
    # 右：事件研究表
    t2 = [["事件", "前3月同比", "后3月同比", "脉冲"]]
    for _, r in ev.iterrows():
        pre = "—" if pd.isna(r["pre_yoy_pct"]) else f"{r['pre_yoy_pct']:.1f}%"
        post = "—" if pd.isna(r["post_yoy_pct"]) else f"{r['post_yoy_pct']:.1f}%"
        pulse = "—" if pd.isna(r["pulse_pp"]) else f"{r['pulse_pp']:+.1f}pp"
        t2.append([str(r["event_month"]), pre, post, pulse])
    add_table(s, 7.35, 1.62, 5.45, 1.75, t2, col_widths=[1.0, 1.35, 1.35, 1.15], font_size=9.5, header_size=9.5)
    bullets(s, 7.35, 3.55, 5.45, 3.3, [
        ("2024-09 中央定调：", "2024Q4 月均成交 211.1 万㎡，较前3月 82.1 万㎡ +157%（含季节因素），政策底确立。"),
        ("2025-05 LPR 下调：", "后3月同比 22.6% vs 前3月 36.5%（脉冲 −14.0pp）——降息未扭转高基数下的放缓。"),
        ("2026-08 武汉新政：", "前3月同比 +9.3% → 后3月 −30.2%（脉冲 −39.5pp）；但土地端溢价向核心集中：091 号 33.14%、133 号 62.27%。"),
    ], size=10.0, space_after=6)
    bullets(s, 0.55, 4.6, 6.6, 2.2, [
        ("政策判断：", "“现房销售 + 封顶预售 + 资金监管”抬高了拿地门槛与资金成本，行业从“高杠杆快周转”切换到“资金实力 + 产品溢价”竞争。"),
        ("对土地市场：", "新政后拍卖热度不降反升，但集中在光谷核心（133 号 114 轮、62.27% 溢价）——资金向“确定性地块”抱团。"),
        ("对成交：", "短期新政造成推盘节奏后移与观望，2026Q4 成交同比深度负增长；2027 年若现房项目集中入市，供应端将迎考验。"),
    ], size=10.0, space_after=5)
    add_footer(s, "数据来源：中国政府网（2024-09-26 政治局会议）、中国人民银行 LPR 公告、武汉市住房和城市更新局、武汉市自然资源和城乡建设局等；详见 config/policy_events.csv")


def s08():
    s = new_slide("05 全市供需 · 成交", f"全市商品住房：1—11月成交 {ytd_26:,.1f} 万㎡（{ytd_yoy:+.1f}%），3月冲高后逐月回落，11月仅 66.3 万㎡")
    picture_fit(s, Q / "d1_sales_trend.png", 0.55, 1.62, 12.25, 4.45, align="center")
    a24 = city.loc["2024-01":"2024-12", "housing_area_wm"].sum()
    a25 = city.loc["2025-01":"2025-12", "housing_area_wm"].sum()
    bullets(s, 0.55, 6.15, 12.25, 0.9, [
        ("年度：", f"2024 年 {a24:,.0f} 万㎡ → 2025 年 {a25:,.0f} 万㎡（{a25 / a24 * 100 - 100:+.1f}%）→ 2026 年 1—11 月 {ytd_26:,.0f} 万㎡（{ytd_yoy:+.1f}%）；套均面积 {last['avg_area']:.1f} ㎡，商品住房占商品房成交面积 {last['housing_share_of_total']:.1f}%（中位约 81%）。"),
        ("结构：", f"3月 148.8 万㎡（+47.7%）为全年高点，10—11 月连续两位数下滑（{city.loc['2026-10', 'housing_area_yoy']:+.1f}% / {last['housing_area_yoy']:+.1f}%）——高基数 + 新政后观望叠加。"),
    ], size=10.4, space_after=3)
    add_footer(s, "数据来源：武汉市住房和城市更新局《新建商品房成交统计情况》（2024-01—2026-11，共 35 期）")


def s09():
    s = new_slide("05 价格与结构", "价格：新房同比 −0.4% 接近回正，二手房同比 −4.1% 仍深；套均 118.3 ㎡ 属结构性回升（光谷反降）")
    picture_fit(s, Q / "d4_price_index.png", 0.55, 1.62, 8.4, 4.2, align="left")
    bullets(s, 9.2, 1.7, 3.6, 4.2, [
        ("新房：", f"70城武汉新建商品住宅同比从 2025-01 的 {city.loc['2025-01', 'new_price_yoy'] - 100:+.1f}% 收窄至 {last['new_price_yoy'] - 100:+.1f}%（{last['new_price_yoy']:.1f}），环比 {last['new_price_mom']:.1f} 仍低于 100。"),
        ("二手房：", f"同比 {last['second_price_yoy'] - 100:+.1f}%，跌幅大于新房——“二手房以价换量、新房靠改善盘撑结构”。"),
        ("套均面积：", f"2026 年 1—11 月 118.3 ㎡（2025 年 111.3 ㎡）——青山、江夏、经科大户型集中放量带动，并非全域改善化；东湖高新区套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡，11 月单月全市 {last['avg_area']:.1f} ㎡。"),
    ], size=10.2, space_after=8)
    bullets(s, 0.55, 6.0, 12.25, 0.95, [
        ("地价房价比：", "091 号 39.8%（楼面价 8,737 ÷ 加权售价 21,970）；四宗比选地块中 132 号 33.7%、091 号 39.8%、133 号 54.6%、063 号 54.9%——高价地必须靠更高售价或更低成本支撑。"),
    ], size=10.4, space_after=3)
    add_footer(s, "数据来源：国家统计局 70 个大中城市商品住宅销售价格指数（武汉）；10_City_Monitor/models 测算")


def s10():
    s = new_slide("06 区域格局", "区域格局：东湖高新区独占 20.3% 份额，江汉、江夏、武昌成第二梯队；外围五区深度调整")
    picture_fit(s, Q / "d2_district_share.png", 0.55, 1.62, 7.6, 4.6, align="left")
    top = sc.nlargest(4, "sales_2026_wm")
    grow = sc.nlargest(3, "yoy_2026_pct")
    fall = sc.nsmallest(4, "yoy_2026_pct")
    bullets(s, 8.35, 1.72, 4.45, 4.5, [
        ("规模：", f"东湖高新区 {top.iloc[0]['sales_2026_wm']:.1f} 万㎡（份额 {top.iloc[0]['share_2026_pct']:.1f}%），汉阳 {top.iloc[1]['sales_2026_wm']:.1f}、武昌 {top.iloc[2]['sales_2026_wm']:.1f}、江夏 {top.iloc[3]['sales_2026_wm']:.1f} 万㎡，四区合计占全市 48.3%。"),
        ("领涨：", f"东湖高新区 {grow.iloc[0]['yoy_2026_pct']:+.1f}%、江汉 {grow.iloc[1]['yoy_2026_pct']:+.1f}%、江夏 {grow.iloc[2]['yoy_2026_pct']:+.1f}%——光谷高增含 3 月集中网签（4,046 套、占 25.4%）且套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡；单凭成交统计无法识别购房者类型与放量原因，需网签明细/客户调研验证。"),
        ("领跌：", f"蔡甸 {fall.iloc[0]['yoy_2026_pct']:+.1f}%、青山 {fall.iloc[1]['yoy_2026_pct']:+.1f}%、新洲 {fall.iloc[2]['yoy_2026_pct']:+.1f}%、汉南 {fall.iloc[3]['yoy_2026_pct']:+.1f}%——远郊以价换量失效、需求向核心收缩。"),
        ("集中度：", "CR3（东湖、汉阳、武昌）约 39.7%，CR5 约 55.0%——份额持续向核心/近核心集中。"),
    ], size=10.6, space_after=8)
    add_footer(s, "数据来源：武汉市住房和城市更新局月度成交统计（2026年1—11月，16区）；份额按成交面积计算")


def s11():
    s = new_slide("06 区域评分卡", "16区楼市健康度评分卡：7 区绿灯（东湖 89.8 最高）、4 区黄灯、5 区红灯（蔡甸 15.8 垫底）")
    picture_fit(s, Q / "scorecard.png", 0.55, 1.6, 7.6, 5.35, align="left")
    tbl = [["排名", "区域", "得分", "灯号"]]
    for _, r in sc.head(4).iterrows():
        tbl.append([str(int(r["rank"])), r["district"], f"{r['score_total']:.1f}", r["rating"]])
    tbl.append(["…", "…", "…", "…"])
    for _, r in sc.tail(4).iterrows():
        tbl.append([str(int(r["rank"])), r["district"], f"{r['score_total']:.1f}", r["rating"]])
    add_table(s, 8.35, 1.68, 4.45, 2.95, tbl, col_widths=[0.6, 1.5, 0.9, 0.8], font_size=9.5, header_size=9.5)
    bullets(s, 8.35, 4.75, 4.45, 2.1, [
        ("权重：", "需求规模 20%、需求动能 25%、份额变化 10%、土地热度 20%、供应健康度 15%、改善度 10%（16区百分位标准化）。"),
        ("绿灯：", "、".join(sc_green["district"].tolist()) + "。"),
        ("红灯：", "、".join(sc_red["district"].tolist()) + "。"),
    ], size=9.0, space_after=4)
    add_footer(s, "方法：analysis/scorecard.py；数据：2026年1—11月分区成交、2025—26年含住宅用地成交；阈值/权重可按城市调整")


def s12():
    s = new_slide("07 土地市场", f"土地：1—11月含住宅成交 {int(land26['land_res_count'].sum())} 宗 / {land26['land_res_amount_yi'].sum():.1f} 亿元，溢价占比 {land26['land_premium_count'].sum() / land26['land_res_count'].sum() * 100:.1f}%（2025年同期 {land25_ytd['land_premium_count'].sum() / land25_ytd['land_res_count'].sum() * 100:.1f}%），冷热两极")
    picture_fit(s, Q / "d5_land_monthly.png", 0.55, 1.62, 12.25, 4.3, align="center")
    prem25 = land25["land_premium_count"].sum() / land25["land_res_count"].sum() * 100
    prem25_ytd = land25_ytd["land_premium_count"].sum() / land25_ytd["land_res_count"].sum() * 100
    bullets(s, 0.55, 6.05, 12.25, 1.0, [
        ("2026 年 1—11 月：", f"含住宅用地成交 {int(land26['land_res_count'].sum())} 宗、{land26['land_res_amount_yi'].sum():.1f} 亿元、{land26['land_res_gfa_wm'].sum():.1f} 万㎡；溢价 {int(land26['land_premium_count'].sum())} 宗（占比 {land26['land_premium_count'].sum() / land26['land_res_count'].sum() * 100:.1f}%）。同期口径：2025 年 1—11 月 {int(land25_ytd['land_res_count'].sum())} 宗、{land25_ytd['land_res_amount_yi'].sum():.1f} 亿元、溢价 {int(land25_ytd['land_premium_count'].sum())} 宗（{prem25_ytd:.1f}%）→ 宗数 −21%、金额 −24%、溢价占比 +6.6pp；11 月单月 17 宗、71.9 亿元（133 号 14.85 亿 / 132 号 5.45 亿）。"),
        ("结构：", f"2025 年 12 月单月集中成交 85 宗、438.2 亿元（2025 全年 {int(land25['land_res_count'].sum())} 宗、{land25['land_res_amount_yi'].sum():.1f} 亿元、溢价占比 {prem25:.1f}%）——跨年比较须用同期口径；2026 年供地“少而精”，核心地块高溢价、外围底价成交——溢价率 133 号 62.27% > 091 号 33.14% > 132 号 12.37%。"),
    ], size=9.8, space_after=3)
    add_footer(s, "数据来源：武汉市自然资源和城乡建设局土地成交信息表、中国土地市场网成交公示（含2026年10—11月补录）；楼面价仅在披露规划建面的地块上计算")


def s13():
    s = new_slide("07 供给领先与土地财政", "供给领先：近12月土地成交建面 ≈ 同期成交面积（潜在供应比 0.90），2025年12月集中供地将压向2027年")
    picture_fit(s, Q / "q_pipeline.png", 0.55, 1.62, 8.3, 4.15, align="left")
    bullets(s, 8.95, 1.72, 3.85, 4.4, [
        ("潜在供应比：", f"截至 2026-10（完整口径）近12月含住宅用地成交建面 {city.loc['2026-10', 'land_gfa_12m_wm']:,.0f} 万㎡ ÷ 成交面积 {city.loc['2026-10', 'housing_area_12m_wm']:,.0f} 万㎡ = {city.loc['2026-10', 'supply_pipeline_ratio']:.2f} 倍。"),
        ("节奏：", "2025-12 单月成交建面 719.8 万㎡（占近12月的 65%），按 12—18 个月入市周期，将在 2027 年形成供应高峰。"),
        ("缺口提示：", "2026-11 补录的 17 宗含住宅地块中 15 宗缺规划建面，当月口径 0.83 被低估；数据契约已标注覆盖率 11.8%。"),
    ], size=10.0, space_after=8)
    bullets(s, 0.55, 6.0, 12.25, 0.95, [
        ("土地财政：", f"2025 年全市土地成交总价 671.3 亿元 / 一般公共预算收入 {budget_2025:,.0f} 亿元 = {land_fiscal:.0f}%；2026 年 1—11 月含住宅用地 {land26['land_res_amount_yi'].sum():.1f} 亿元——土地收入仍是财政重要来源，但“缩量提价”下总量贡献下降。"),
    ], size=10.4, space_after=3)
    add_footer(s, "数据来源：10_City_Monitor 指标层；土地成交建面为已披露规划建面合计；潜在供应比为滚动12月口径")


def s14():
    s = new_slide("08 宏观相关性与弹性", f"宏观弹性：武汉成交累计同比 ≈ {alpha:.1f} + {beta:.2f} × 全国销售同比（R²={r2A:.2f}），全国周期仍是最大单一因子")
    picture_fit(s, Q / "q_corr.png", 0.55, 1.62, 6.9, 3.55, align="left")
    t = [["模型", "n", "R²", "调整R²"]]
    for _, r in reg_sum.iterrows():
        t.append([r["model"], str(int(r["n"])), f"{r['r2']:.2f}", f"{r['adj_r2']:.2f}"])
    add_table(s, 7.65, 1.68, 5.15, 1.55, t, col_widths=[1.6, 0.6, 0.8, 0.9], font_size=9.5, header_size=9.5)
    rb = reg[reg["model"].isin(["A 单变量", "B 加价格"])].copy()
    t2 = [["变量", "系数", "t值"]]
    for _, r in rb.iterrows():
        t2.append([r["variable"].replace("全国销售面积同比", "全国销售同比"), f"{r['coef']:.2f}", f"{r['t']:.2f}"])
    add_table(s, 7.65, 3.35, 5.15, 1.9, t2, col_widths=[2.6, 1.0, 0.9], font_size=9.0, header_size=9.0)
    bullets(s, 0.55, 5.35, 12.25, 1.6, [
        ("读法：", f"全国销售面积累计同比与武汉成交累计同比同步相关 r = {corr_nat0:+.2f}（滞后 0 月，n=19），是最强单一因子；加入武汉二手房价同比后 R² 由 {r2A:.2f} 升至 {r2B:.2f}（价格与成交同向共振，非因果）。"),
        ("利率：", "5Y LPR 12 个月变动模型样本仅 11 期（2026-01 起）、系数不稳健，仅作方向参考；当前 LPR 已连续 19 期持平，利率不再是边际变量。"),
        ("样本局限：", "2025-01—2026-11 仅 19—23 个月度观测、且含 2025 年高增长与 2026 年回落两段；模型用于提炼“弹性方向”，不用于点预测。"),
    ], size=10.2, space_after=5)
    add_footer(s, "方法：analysis/macro_link.py；OLS 标准误未做 HAC 调整；无 scipy，未报告 p 值，|t|>2 粗略视为显著")


def s15():
    s = new_slide("09 情景传导（2027）", f"情景传导：基准（全国 −12%）→ 武汉 2027 成交 {scen.loc[scen['scenario'] == '基准', 'wh_sales_yoy_model'].iloc[0]:+.1f}%、1,021 万㎡；可承受楼面价 8,800 元/㎡")
    picture_fit(s, Q / "q_scenario.png", 0.55, 1.62, 6.3, 3.5, align="left")
    t = [["情景", "全国销售", "武汉成交", "2027面积", "可承受楼面价", "vs 091"]]
    for _, r in scen.iterrows():
        t.append([r["scenario"], f"{r['national_sales_yoy']:.0f}%", f"{r['wh_sales_yoy_model']:+.1f}%",
                  f"{r['wh_area_2027_wm']:,.0f} 万㎡", f"{r['affordable_floor_40pct']:,.0f} 元/㎡", f"{r['buffer_vs_091_floor']:+,.0f}"])
    add_table(s, 7.1, 1.7, 5.7, 1.9, t, col_widths=[0.65, 0.8, 0.9, 1.15, 1.25, 0.8], font_size=9.0, header_size=8.8)
    bullets(s, 7.1, 3.75, 5.7, 2.9, [
        ("假设：", "2026 年 1—11 月年化基数 1,024 万㎡；弹性取自模型 A；可承受楼面价 = 光谷中心城参考售价 22,000 元/㎡ ×（1+房价变动）× 40%。"),
        ("基准：", "2027 年武汉成交 1,021 万㎡（−0.3%），房价横盘；可承受楼面价 8,800 元/㎡ vs 091 成交 8,737 元/㎡——安全垫仅 63 元/㎡（0.7%）。"),
        ("含义：", "地价已充分定价“止跌回稳”；若全国销售降幅无法收窄至 −12% 以内，高地价地块将率先承压——拿地须以销定价、留足安全垫。"),
    ], size=9.8, space_after=6)
    add_footer(s, "方法：analysis/macro_link.py；参考售价 22,000 元/㎡ 为 091 号地块可研假设；情景为研究假设，不构成预测/投资建议")


def s16():
    s = new_slide("10 拿地机会地图", "拿地机会地图：东湖高新区“高动能 + 低供应”独居机会区；经开区土地放量 60.8 亿但潜在供应比 8.5 倍")
    picture_fit(s, Q / "opportunity_map.png", 0.55, 1.6, 8.3, 5.3, align="left")
    d = sc.set_index("district")
    bullets(s, 8.95, 1.7, 3.85, 4.9, [
        ("机会区（右上）：", f"东湖高新区（同比 +225%、供应比 {d.loc['东湖高新区', 'pipeline_ratio']:.1f}）；武昌、江汉、江夏同处“高动能 + 低供应”。"),
        ("谨慎区（左上）：", f"新洲供应比 {d.loc['新洲区', 'pipeline_ratio']:.0f} 倍、蔡甸 {d.loc['蔡甸区', 'pipeline_ratio']:.1f} 倍、青山 {d.loc['青山区', 'pipeline_ratio']:.1f} 倍——需求收缩叠加天量潜在供应。"),
        ("特殊：经开区", f"2026 年含住宅用地成交 {d.loc['经济开发区', 'land_amount_2026']:.1f} 亿元（全市第一），但潜在供应比 {d.loc['经济开发区', 'pipeline_ratio']:.1f} 倍、成交同比仅 {d.loc['经济开发区', 'yoy_2026_pct']:+.1f}%——需 2—3 年消化。"),
        ("用法：", "横轴需求动能、纵轴潜在供应比（反向：越靠下越好）、气泡=成交规模、颜色=评分卡灯号。"),
    ], size=9.6, space_after=6)
    add_footer(s, "数据：analysis/scorecard.py；潜在供应比 = 2025—26 含住宅用地成交建面 ÷ 2026 年 1—11 月成交面积；纵轴对数刻度")


def s17():
    s = new_slide("10 重点地块比选", "四宗光谷地块比选：132 号安全垫最厚（净利率 16.2%）；现房情景下四宗均需追加资本金（091 约 0.48 亿元）")
    picture_fit(s, Q / "plot_compare.png", 0.55, 1.62, 6.4, 3.6, align="left")
    t = [["地块", "楼面价", "假设售价", "净利率", "IRR", "安全垫"]]
    for _, r in plots.iterrows():
        t.append([r["地块编号"].replace("P(2026)", ""), f"{r['楼面价(元/㎡)']:,.0f}", f"{r['假设加权售价(元/㎡)']:,.0f}",
                  f"{r['净利率(%)']:.1f}%", f"{r['全投资IRR(%)']:.1f}%", f"{r['售价安全垫(%)']:+.1f}%"])
    add_table(s, 7.15, 1.7, 5.65, 2.1, t, col_widths=[0.95, 0.9, 1.0, 0.85, 0.8, 0.9], font_size=9.2, header_size=9.0)
    _g = plots.set_index("地块编号")
    _f = lambda code, col: _g.loc[code, col]
    bullets(s, 7.15, 3.95, 5.65, 2.75, [
        ("132 号（建发·金茂）：", f"楼面价 7,405 元/㎡、同板块同售价假设下净利率 {_f('P(2026)132号','净利率(%)'):.1f}%、IRR {_f('P(2026)132号','全投资IRR(%)'):.1f}%——安全垫 {_f('P(2026)132号','售价安全垫(%)'):+.1f}%，四宗中最优。"),
        ("133 号（绿城，溢价 62.27%）：", f"楼面价 16,504 元/㎡；假设售价 30,222 元/㎡ 下净利率仅 {_f('P(2026)133号','净利率(%)'):.1f}%，需 {_f('P(2026)133号','10%净利率所需售价(元/㎡)'):,.0f} 元/㎡ 才达 10% 净利率。"),
        ("063 号（汉成）：", f"楼面价 14,738 元/㎡、净利率 {_f('P(2026)063号','净利率(%)'):.1f}%——需 {_f('P(2026)063号','10%净利率所需售价(元/㎡)'):,.0f} 元/㎡；高价地盈利依赖“产品溢价 + 成本控制”。"),
        ("现房情景（新增）：", f"开发贷触顶后需追加资本金：091 约 {_f('P(2026)091号','现房追加资本金(亿元)'):.2f} 亿元（资本金 IRR {_f('P(2026)091号','资本金IRR(%)'):.1f}%→{_f('P(2026)091号','现房资本金IRR(%)'):.1f}%）、132 约 {_f('P(2026)132号','现房追加资本金(亿元)'):.2f} 亿元（{_f('P(2026)132号','资本金IRR(%)'):.1f}%→{_f('P(2026)132号','现房资本金IRR(%)'):.1f}%）、133 约 {_f('P(2026)133号','现房追加资本金(亿元)'):.2f} 亿元；132/133/063 售价为示例假设，待竞品调研校准。"),
    ], size=8.9, space_after=3)
    add_footer(s, "方法：models/plot_engine.py + config/projects/*.yaml（与 06_Financial_Model 同口径）；132/133/063 售价为示例假设，不构成投资建议")


def s18():
    s = new_slide("11 结论与跟踪清单", "结论与跟踪：武汉进入“量稳价筑底”的窗口期，拿地聚焦光谷核心并守住 40% 地价房价比红线")
    # 左：三条结论
    tb(s, 0.55, 1.58, 6.0, 0.3, "核心判断", size=13, bold=True, color=NAVY)
    concl = [
        ("周期：", "全国磨底、武汉先稳。2026 年 1—11 月武汉成交 −3.9% vs 全国 −14.6%、新房价格 −0.4% 接近回正；2027 年基准情景成交约 1,021 万㎡（−0.3%）。"),
        ("结构：", "“一超多强”继续深化——东湖高新区（份额 20.3%、+14.3pp）为唯一量价地三热区域，但 3 月集中网签 4,046 套（占 25.4%）、套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡，高增≠改善热；核心区（武昌、江汉）与近郊（江夏）为第二梯队；远郊红灯区回避。"),
        ("拿地：", "地价房价比 40% 红线不可破：091 号 39.8% 已贴上限；132 号（33.7%）安全垫最厚；133/063 高溢价地块（54.6%/54.9%）需 30,000 元/㎡ 以上售价支撑。"),
    ]
    y = 1.95
    for i, (lead, txt) in enumerate(concl):
        rect(s, 0.55, y, 6.0, 1.16, fill=PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
        rect(s, 0.55, y, 0.08, 1.16, fill=[GOLD, TEAL, NAVY][i])
        tb(s, 0.78, y + 0.08, 5.6, 0.3, lead, size=11.5, bold=True, color=NAVY)
        tb(s, 0.78, y + 0.4, 5.65, 0.72, txt, size=9.8, color=GREY, line_spacing=1.1)
        y += 1.24

    # 右：跟踪清单
    tb(s, 6.85, 1.58, 5.95, 0.3, "月度跟踪清单（下期看板自动更新）", size=13, bold=True, color=NAVY)
    track = [
        ["指标", "当前值（2026-11）", "预警线"],
        ["全市商品住房成交面积（累计同比）", f"{last['housing_area_ytd_yoy']:+.1f}%", "低于 −10%"],
        ["新建商品住宅价格指数（同比）", f"{last['new_price_yoy']:.1f}", "低于 98"],
        ["二手住宅价格指数（同比）", f"{last['second_price_yoy']:.1f}", "低于 94"],
        ["含住宅用地溢价宗数占比", f"{land26['land_premium_count'].sum() / land26['land_res_count'].sum() * 100:.1f}%", "高于 25% 过热"],
        ["潜在供应比（滚动12月）", f"{city.loc['2026-10', 'supply_pipeline_ratio']:.2f} 倍", "高于 1.2"],
        ["5年期以上 LPR", f"{last['lpr_5y']:.2f}%", "再次下调为宽松信号"],
        ["全国销售面积累计同比", f"{n26['sales_area_yoy']:+.1f}%", "低于 −15%"],
    ]
    add_table(s, 6.85, 1.98, 5.95, 3.3, track, col_widths=[2.5, 1.75, 1.7], font_size=9.0, header_size=9.0)
    rect(s, 6.85, 5.45, 5.95, 1.35, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
    tb(s, 7.05, 5.53, 5.6, 0.3, "下一步（下月/下季）", size=11.5, bold=True, color=GOLD)
    tb(s, 7.05, 5.85, 5.6, 0.9, "① 每月初住更局发布后跑一遍 run_all.py 更新看板；② 补齐预售证/库存数据，把“去化周期”纳入指标体系；③ 用实地竞品调研校准 132/133/063 的售价假设；④ 跟踪 8·28 新政后取证节奏与 2027 年现房项目入市。", size=9.3, color=WHITE, line_spacing=1.12)
    add_footer(s, "数据来源：10_City_Monitor 城市行情监测体系（config·etl·warehouse·analysis·models·reporting）；本页为研究结论，不构成投资建议")


def main():
    for fn in [s01, s02, s03, s04, s05, s06, s07, s08, s09, s10, s11, s12, s13, s14, s15, s16, s17, s18]:
        fn()
    assert len(prs.slides) == TOTAL_PAGES, len(prs.slides)
    out_pptx = REPORT / "武汉房地产市场季度研判_2026Q4.pptx"
    prs.save(out_pptx)
    print("PPT saved:", out_pptx, "slides:", len(prs.slides))
    import shutil as _sh
    soffice = _sh.which("soffice") or next((x for x in [
        "C:/Program Files/LibreOffice/program/soffice.exe", "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
        "/usr/bin/soffice", "/opt/libreoffice/program/soffice"] if Path(x).exists()), None)
    if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(REPORT), str(out_pptx)],
                       check=True, timeout=300)
        print("PDF:", out_pptx.with_suffix(".pdf"), out_pptx.with_suffix(".pdf").exists())
    else:
        print("未找到 LibreOffice，跳过 PDF 导出")


if __name__ == "__main__":
    main()