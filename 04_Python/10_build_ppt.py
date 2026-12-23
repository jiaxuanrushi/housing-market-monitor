# -*- coding: utf-8 -*-
"""
10_build_ppt.py
任务05：生成 18 页专题研究 PPT ——《武汉住宅市场区域分化与光谷中心城投资机会研究》
输出：08_Report/武汉住宅市场区域分化与光谷中心城投资机会研究_P2026_091号地块.pptx
并调用 LibreOffice 导出同名 PDF；同时生成 PPT 专用的 2 张补充图表（敏感性热力图、成本结构图）。
"""
import subprocess
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib import font_manager as fm
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
CHARTS = ROOT / "07_Charts"
REPORT = ROOT / "08_Report"
REPORT.mkdir(exist_ok=True)
XLSX = ROOT / "06_Financial_Model" / "武汉光谷091地块投资动态测算模型.xlsx"

_FONT_CANDS = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc",
]
FONT_PATH = next((p for p in _FONT_CANDS if Path(p).exists()), None)
if FONT_PATH:
    fm.fontManager.addfont(FONT_PATH)
    FONT_NAME = fm.FontProperties(fname=FONT_PATH).get_name()
else:
    FONT_NAME = "DejaVu Sans"
plt.rcParams["font.sans-serif"] = [FONT_NAME]
plt.rcParams["axes.unicode_minus"] = False

# ---------------- 配色 ----------------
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

prs = Presentation()
prs.slide_width = Inches(SW)
prs.slide_height = Inches(SH)
BLANK = prs.slide_layouts[6]

TOTAL_PAGES = 18
_page = [0]


# ---------------- 基础工具 ----------------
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
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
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
        sp.line.color.rgb = line; sp.line.width = Pt(0.75)
    sp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        sp.adjustments[0] = radius
    return sp


def new_slide(kicker, title, page=True):
    s = prs.slides.add_slide(BLANK)
    _page[0] += 1
    # 顶部品牌条
    rect(s, 0, 0, SW, 0.10, fill=NAVY)
    rect(s, 0, 0.10, 2.0, 0.04, fill=GOLD)
    # kicker
    tb(s, 0.55, 0.30, 8.0, 0.30, kicker, size=11, bold=True, color=TEAL)
    # 标题（按长度自适应字号，避免两行标题压线）
    n = len(title)
    size = 21 if n <= 30 else (19.5 if n <= 38 else (18 if n <= 46 else 17))
    tb(s, 0.55, 0.56, 12.2, 0.88, title, size=size, bold=True, color=NAVY, line_spacing=1.04)
    # 分隔线
    rect(s, 0.55, 1.47, 12.23, 0.012, fill=RGBColor(0xD9, 0xE2, 0xF3))
    # 注：页脚统一由各页末尾显式调用 add_footer(s, source)，此处不再自动添加（否则页脚重叠）
    return s


def add_footer(s, source=None):
    rect(s, 0.55, 7.08, 12.23, 0.008, fill=RGBColor(0xD0, 0xD7, 0xE0))
    src = source or "数据来源：武汉市住房和城市更新局、武汉市自然资源和城乡建设局、中国土地市场网及公开报道；本页为项目研究整理"
    tb(s, 0.55, 7.12, 10.8, 0.26, src, size=7.5, color=MIDGREY)
    tb(s, 11.9, 7.12, 0.9, 0.26, f"{_page[0]:02d} / {TOTAL_PAGES:02d}", size=8, color=MIDGREY, align=PP_ALIGN.RIGHT)


def bullets(slide, x, y, w, h, items, size=12.5, color=GREY, lead_color=NAVY, marker="▪  ",
            marker_color=GOLD, space_after=7, line_spacing=1.14):
    """items: list of str 或 (加粗前缀, 正文)"""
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
            r1 = p.add_run(); r1.text = lead
            _set_run_font(r1, size=size, bold=True, color=lead_color)
            r2 = p.add_run(); r2.text = rest
            _set_run_font(r2, size=size, bold=False, color=color)
        else:
            r = p.add_run(); r.text = it
            _set_run_font(r, size=size, bold=False, color=color)
    return box


def picture_fit(slide, path, x, y, w, h, align="center"):
    img = Image.open(path)
    iw, ih = img.size
    scale = min(w / iw, h / ih)
    nw, nh = iw * scale, ih * scale
    if align == "center":
        nx = x + (w - nw) / 2
    elif align == "left":
        nx = x
    else:
        nx = x + (w - nw)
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
            val = str(data[r][c])
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (c > 0 and (align_center_cols is None or c in align_center_cols)) else PP_ALIGN.LEFT
            run = p.add_run(); run.text = val
            if r == 0:
                _set_run_font(run, size=header_size, bold=True, color=WHITE)
                cell.fill.solid(); cell.fill.fore_color.rgb = header_fill
            else:
                bold = (c == 0 and first_col_bold) or (highlight_rows and r in highlight_rows)
                _set_run_font(run, size=font_size, bold=bool(bold), color=GREY)
                cell.fill.solid()
                cell.fill.fore_color.rgb = highlight_fill if (highlight_rows and r in highlight_rows) else (WHITE if r % 2 else PALE)
    return table


# =========================================================
# 补充图表（PPT 专用）
# =========================================================
def build_extra_charts():
    wb = load_workbook(XLSX, data_only=True)
    ws = wb["08_敏感性分析"]
    mat = np.array([[ws.cell(r, c).value for c in range(2, 7)] for r in range(7, 12)], dtype=float) * 100
    prices = [18000, 20000, 22000, 24000, 26000]
    costs = [3500, 4000, 4500, 5000, 5500]

    fig, ax = plt.subplots(figsize=(7.6, 4.6), dpi=170)
    im = ax.imshow(mat, cmap="RdYlGn", vmin=-6, vmax=24, aspect="auto")
    for i in range(mat.shape[0]):
        for j in range(mat.shape[1]):
            ax.text(j, i, f"{mat[i, j]:.1f}%", ha="center", va="center", fontsize=11,
                    color="white" if mat[i, j] < 3 or mat[i, j] > 20 else "#1a1a1a", fontweight="bold")
    ax.set_xticks(range(len(prices))); ax.set_xticklabels([f"{p:,}" for p in prices], fontsize=9.5)
    ax.set_yticks(range(len(costs))); ax.set_yticklabels([f"{c:,}" for c in costs], fontsize=9.5)
    ax.set_xlabel("销售均价（元/㎡）", fontsize=10)
    ax.set_ylabel("建安成本（元/㎡规划建面）", fontsize=10)
    ax.set_title("销售净利率敏感性矩阵（含所得税，财务费用取基准 3,659 万元）", fontsize=11, fontweight="bold")
    ax.grid(False)
    for i in range(mat.shape[0]):
        for j in range(mat.shape[1]):
            pass
    fig.tight_layout()
    fig.savefig(CHARTS / "11_敏感性热力图.png", facecolor="white")
    plt.close(fig)

    # 成本结构
    labels = ["土地成本", "建安成本", "其他开发成本", "营销管理费用", "增值税及附加\n+土地增值税", "财务费用"]
    vals = [58660, 30213, 10071, 7000.9, 9801.2, 3658.8]
    colors = ["#1F3864", "#2E86AB", "#5FA8C9", "#9CC3D5", "#C9A227", "#B0B7C0"]
    fig, ax = plt.subplots(figsize=(8.4, 4.2), dpi=170)
    labels2 = ["土地成本", "建安成本", "其他开发成本", "营销管理费用", "增值税及附加+土地增值税", "财务费用"]
    bars = ax.barh(labels2[::-1], vals[::-1], color=colors[::-1], height=0.62)
    for b, v in zip(bars, vals[::-1]):
        ax.text(v + 900, b.get_y() + b.get_height() / 2, f"{v:,.0f} 万元（{v/119405*100:.1f}%）", va="center", fontsize=9.5)
    ax.set_xlim(0, 86000)
    ax.set_xlabel("金额（万元）", fontsize=10)
    ax.set_title("总成本费用构成（合计 119,405 万元）", fontsize=11, fontweight="bold")
    ax.tick_params(axis="y", labelsize=9.5)
    fig.tight_layout()
    fig.savefig(CHARTS / "12_成本结构.png", facecolor="white", bbox_inches="tight")
    plt.close(fig)
    print("extra charts saved")


# =========================================================
# 01 封面
# =========================================================
def s01():
    s = prs.slides.add_slide(BLANK)
    _page[0] += 1
    rect(s, 0, 0, SW, SH, fill=NAVY)
    rect(s, 0, 0, 0.22, SH, fill=GOLD)
    rect(s, 9.9, 0, 3.43, SH, fill=RGBColor(0x17, 0x2B, 0x4D))
    tb(s, 0.9, 1.25, 8.6, 0.4, "PERSONAL RESEARCH PROJECT ｜ 房地产投资研究", size=13, bold=True, color=GOLD)
    tb(s, 0.9, 1.95, 8.9, 1.9, "武汉住宅市场区域分化\n与光谷中心城投资机会研究", size=40, bold=True, color=WHITE, line_spacing=1.12)
    rect(s, 0.92, 4.08, 1.6, 0.06, fill=GOLD)
    tb(s, 0.9, 4.32, 8.8, 0.6, "——以光谷中心城 P(2026)091 号地块为例", size=20, color=RGBColor(0xC9, 0xD6, 0xE8))
    tb(s, 0.9, 5.55, 8.6, 0.4, "数据截至 2026 年 11 月｜研究时间：2026 年 12 月", size=13, color=RGBColor(0xB4, 0xC2, 0xD6))
    tb(s, 0.9, 6.0, 8.6, 0.4, "Python · SQL · Excel 财务建模 · 市场研究 · 竞争分析 · 数据可视化", size=11.5, color=RGBColor(0x8F, 0xA3, 0xBF))
    # 右侧要点
    tb(s, 10.25, 1.35, 2.8, 0.35, "研究框架", size=12, bold=True, color=GOLD)
    items = ["官方公开数据采集", "Python 清洗与建库", "SQL 商业分析（12题）", "区域市场研究", "土地投资研究", "Excel 动态测算模型", "投资研究专题报告"]
    for i, it in enumerate(items):
        yy = 1.85 + i * 0.62
        tb(s, 10.25, yy, 0.35, 0.3, f"0{i+1}", size=11, bold=True, color=GOLD)
        tb(s, 10.68, yy, 2.4, 0.3, it, size=11.5, color=WHITE)
        if i < len(items) - 1:
            rect(s, 10.26, yy + 0.42, 2.7, 0.008, fill=RGBColor(0x3A, 0x50, 0x75))


# =========================================================
# 02 核心结论
# =========================================================
def s02():
    s = new_slide("EXECUTIVE SUMMARY · 核心结论", "核心结论：总量弱平衡下的“结构性热土”，高溢价拿地能否成立取决于产品溢价与销售制度")
    items = [
        ("① 市场总量弱平衡、区域剧烈分化。", "2026年1—11月全市商品住房成交 939 万㎡、同比 −3.9%；东湖高新区成交 190.8 万㎡、同比 +225%，市场份额一年提升 14.3 个百分点至 20.3%，成为全市第一大成交区域。"),
        ("② 土地市场“整体底价、核心高溢价”。", "2026年1—11月含住宅用地溢价成交宗数占比 16.3%（8/49 宗），2025年同期为 9.7%（6/62 宗）→ 同期口径 +6.6pp；光谷核心地块楼面价从 7,405 元/㎡ 到 16,504 元/㎡，最高溢价 62.27%（绿城 P(2026)133号）。"),
        ("③ 091号地块站在“高位”。", "2026-10-16 经 7 家企业 66 轮竞价，湖北天创以 5.87 亿元、楼面价 8,737 元/㎡ 竞得，溢价 33.14%，楼面价约为光谷住宅成交均价的 40%（地价房价比）。"),
        ("④ 基准测算可投，但安全边际偏薄。", "按 22,000 元/㎡ 加权售价、4,500 元/㎡ 建安测算：净利率 11.0%、全投资 IRR 9.6%（税后）、净利润 1.55 亿元；保本售价 18,295 元/㎡，实现 10% 净利率需 21,562 元/㎡。"),
        ("⑤ 现房销售新政是最大制度变量。", "若由“封顶后预售”转为“现房销售”，销售回款后移约 10 个月，利息由 3,659 万元增至 5,692 万元，且开发贷额度用尽后需追加资本金约 4,800 万元；全投资 IRR 由 9.6% 降至 6.9%、资本金 IRR 由 13.1% 降至 8.6%，跌破 8% 投资门槛。"),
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
    add_footer(s, "数据来源：官方月度成交统计、土地成交信息表及成交公示、项目测算模型（06_Financial_Model）；详见各页脚注")


# =========================================================
# 03 市场环境：政策及区域背景
# =========================================================
def s03():
    s = new_slide("01 市场环境", "政策端“现房销售”定调、需求端“光谷独强”：2026年武汉楼市在分化中完成筑底尝试")
    # 左：政策时间线
    tb(s, 0.55, 1.58, 6.0, 0.32, "政策背景：商品住房销售制度调整（“8·28”新政）", size=13, bold=True, color=NAVY)
    steps = [
        ("2026-08-28", "《关于完善商品住房销售制度的通知》发布，调整新出让土地商品住房销售方式。"),
        ("2026-09-11", "新政后首场土拍：8 宗房地产用地全部成交，总价 23.41 亿元，保利发展溢价 14.07% 竞得白沙洲 P(2026)078号。"),
        ("2026-09-30", "武汉《实施意见》明确：8月28日后新出让土地的商品住房项目优先选择现房销售；预售项目需达到封顶要求，并强化预售资金监管。"),
        ("2026-10-16", "光谷 P(2026)091号经 7 家企业 66 轮竞价、溢价 33.14% 成交 —— 新政后资金实力与产品能力向核心地块集中。"),
    ]
    y = 1.98
    for i, (d, txt) in enumerate(steps):
        rect(s, 0.62, y + 0.05, 0.13, 0.13, fill=GOLD, shape=MSO_SHAPE.OVAL)
        if i < len(steps) - 1:
            rect(s, 0.675, y + 0.2, 0.02, 0.86, fill=RGBColor(0xC5, 0xCF, 0xDD))
        tb(s, 0.92, y - 0.02, 1.15, 0.3, d, size=10, bold=True, color=TEAL)
        tb(s, 2.05, y - 0.03, 4.55, 0.95, txt, size=10.5, color=GREY, line_spacing=1.12)
        y += 1.12
    # 右：KPI
    tb(s, 6.95, 1.58, 5.8, 0.32, "市场背景：2026年1—11月武汉房地产市场关键数据", size=13, bold=True, color=NAVY)
    kpi_card(s, 6.95, 2.0, 2.75, 1.12, "939 万㎡", "商品住房成交面积（同比 −3.9%）")
    kpi_card(s, 9.85, 2.0, 2.9, 1.12, "79,371 套", "商品住房成交套数（同比 −9.2%）")
    kpi_card(s, 6.95, 3.25, 2.75, 1.12, "20.3%", "东湖高新区成交面积份额（+14.3pp）")
    kpi_card(s, 9.85, 3.25, 2.9, 1.12, "16.3%", "2026年含住宅用地溢价宗数占比")
    bullets(s, 6.95, 4.62, 5.85, 2.1, [
        ("总量：", "2024年 1,225万㎡ → 2025年 1,220万㎡（−0.4%）→ 2026年1—11月 939万㎡（−3.9%），成交面积在低位企稳。"),
        ("结构：", "“中心城区改善+光谷产业人口”成为主要支撑，远城区（蔡甸、青山、新洲、东西湖）同比降幅均超过 45%。"),
        ("土地：", "2026年含住宅用地成交 177 亿元、49 宗，金额同比 2025 年（671 亿元）明显收缩，但核心地块溢价率创新高。"),
    ], size=10.5, space_after=5)
    add_footer(s, "数据来源：武汉市住房和城市更新局、武汉市自然资源和城乡建设局；政策文件见官方公开信息")


# =========================================================
# 04 武汉住宅市场
# =========================================================
def s04():
    s = new_slide("02 武汉住宅市场 · 成交量", "总量弱平衡、节奏前高后低：2026年1—11月商品住房成交面积 939 万㎡，同比 −3.9%")
    picture_fit(s, CHARTS / "01_武汉住宅成交趋势.png", 0.45, 1.55, 8.55, 5.2)
    bullets(s, 9.2, 1.62, 3.6, 5.2, [
        ("年度：", "2025年成交面积 1,220 万㎡，同比 −0.4%，基本持平；2026年1—11月 939 万㎡，同比 −3.9%，套数同比 −9.2%（套均面积上行）。"),
        ("节奏：", "2026年3月出现 148.8 万㎡ 的年内脉冲（单月同比 +47.7%），此后逐月回落，11月仅 66.3 万㎡。"),
        ("年末：", "2024年12月 318.9 万㎡、2025年12月 243.3 万㎡，“年末冲量”特征显著，12月数据尚未发布（后续补充）。"),
        ("结构：", "商品住房占商品房成交面积 80.9%（中位数），住宅是绝对主力；写字楼、商业占比低且波动大。"),
    ], size=11, space_after=6)
    add_footer(s)


# =========================================================
# 05 区域竞争格局
# =========================================================
def s05():
    s = new_slide("02 区域竞争格局 · 市场份额", "东湖高新区份额升至 20.3%、一年提升 14.3 个百分点；蔡甸、青山、东西湖让出份额")
    picture_fit(s, CHARTS / "02_各区域市场份额.png", 0.45, 1.55, 8.4, 5.2)
    bullets(s, 9.05, 1.62, 3.75, 5.2, [
        ("第一梯队：", "东湖高新区 20.3%（+14.3pp）、汉阳区 10.2%（−0.4pp）、武昌区 9.2%（+2.2pp）、江夏区 8.6%（+4.1pp）。"),
        ("份额提升：", "东湖高新区、江夏区、江汉区（+4.0pp）、武昌区；上半年江汉区、江夏区均出现集中放量。"),
        ("份额下降：", "蔡甸区 −6.6pp、青山区 −5.5pp、东西湖区 −4.5pp、江岸区 −3.6pp、黄陂区 −2.4pp。"),
        ("含义：", "市场份额向光谷—武昌—江夏走廊集中；但东湖高新区高增含 3 月集中网签（当月 4,046 套、占其 1—11 月成交套数 25.4%，套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡），远城区以价换量未能守住份额。"),
    ], size=11, space_after=6)
    add_footer(s)


# =========================================================
# 06 区域增长表现：四象限
# =========================================================
def s06():
    s = new_slide("02 区域增长表现 · 四象限", "区域市场四象限：东湖高新区“规模+增长”双高，蔡甸、青山、新洲、东西湖显著承压")
    picture_fit(s, CHARTS / "04_区域市场变化_四象限.png", 0.45, 1.55, 8.5, 5.2)
    bullets(s, 9.15, 1.62, 3.65, 5.3, [
        ("明星（规模大+增长）：", "东湖高新区 —— 2026年1—11月 190.8 万㎡、+225.0%，规模与增速双第一；但含 3 月集中网签（当月 4,046 套、占 25.4%），套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡；单凭成交统计无法识别购房者类型，需网签明细/客户调研验证。"),
        ("机会（规模小+高增长）：", "江汉区 +148.8%、江夏区 +85.4%、长江新区 +49.9%。"),
        ("承压（规模大+下滑）：", "汉阳区 −7.2%、江岸区 −36.7%、东西湖区 −45.6%、硚口区 −33.1%。"),
        ("收缩（规模小+下滑）：", "蔡甸区 −73.2%、青山区 −62.4%、新洲区 −60.2%、汉南区 −57.3%、黄陂区 −44.7%。"),
    ], size=10.5, space_after=5)
    add_footer(s, "数据来源：武汉市住房和城市更新局；同比口径为2026年1—11月 vs 2025年1—11月；虚线为规模中位数与零增长线")


# =========================================================
# 07 产品成交结构
# =========================================================
def s07():
    s = new_slide("02 产品成交结构 · 套均面积", "套均成交面积回升至 118.3 ㎡是结构性现象：青山、江夏、经开“变大”，东湖高新区套均反而下降")
    picture_fit(s, CHARTS / "05_套均成交面积趋势.png", 0.45, 1.55, 8.3, 3.55)
    # 下方：区域套均面积变化表
    data = [
        ["区域", "2024年", "2025年", "2026年1—11月", "较2025年变化"],
        ["青山区", "103.4", "103.5", "123.9", "+20.4"],
        ["江夏区", "110.8", "100.5", "115.0", "+14.5"],
        ["经济开发区", "116.6", "110.9", "121.3", "+10.4"],
        ["黄陂区", "111.8", "110.6", "120.1", "+9.5"],
        ["武昌区", "128.2", "121.4", "129.0", "+7.6"],
        ["新洲区", "110.1", "120.4", "111.1", "−9.3"],
        ["东湖高新区", "110.4", "125.5", "119.6", "−5.9"],
        ["江岸区", "122.4", "132.5", "129.2", "−3.3"],
    ]
    add_table(s, 0.55, 5.12, 8.2, 1.85, data, col_widths=[1.5, 1.1, 1.1, 1.5, 1.4], font_size=8.5, header_size=8.5)
    bullets(s, 8.95, 1.62, 3.85, 5.2, [
        ("全市：", "套均成交面积 114.2㎡（2024）→ 111.3㎡（2025）→ 118.3㎡（2026年1—11月），2026年提升 6.9㎡——主要由青山、江夏、经开等大户型集中放量带动，不等于全域改善需求上升。"),
        ("区域：", "青山 +20.4㎡、江夏 +14.5㎡、经开 +10.4㎡、黄陂 +9.5㎡、武昌 +7.6㎡。"),
        ("反向：", "新洲 −9.3㎡、东湖高新区 −5.9㎡（同期口径）、江岸 −3.3㎡ —— 光谷套均下探、面积结构向中小户型偏移。"),
        ("启示：", "091号地块 1.5 容积率、115—175㎡ 的改善定位，不能由成交结构直接证明——需以客户研究（支付意愿、总价承受、竞品选择）验证 22,000 元/㎡ 的假设。"),
    ], size=10.5, space_after=5)
    add_footer(s, "数据来源：武汉市住房和城市更新局；套均成交面积=商品住房成交面积÷成交套数；*东湖高新区 2025 年为 1—11 月同期口径（125.5㎡），其余区域为全年口径")


# =========================================================
# 08 武汉土地市场
# =========================================================
def s08():
    s = new_slide("03 武汉土地市场 · 总量与溢价", "土地市场“整体底价、核心高溢价”：2026年溢价宗数占比升至 16.3%，光谷核心地块溢价最高 62.27%")
    picture_fit(s, CHARTS / "06_土地成交金额.png", 0.45, 1.55, 7.4, 4.7)
    kpi_card(s, 8.05, 1.62, 2.3, 1.05, "62 宗", "2025年1—11月（233.1亿元）")
    kpi_card(s, 10.45, 1.62, 2.33, 1.05, "49 宗", "2026年1—11月（177.0亿元）")
    kpi_card(s, 8.05, 2.78, 2.3, 1.05, "9.7% → 16.3%", "溢价成交宗数占比（同期口径）")
    kpi_card(s, 10.45, 2.78, 2.33, 1.05, "26.8% → 26.7%", "溢价地块平均溢价率")
    bullets(s, 8.05, 3.98, 4.75, 3.1, [
        ("总量（同期）：", "2025年1—11月 62 宗、233.1 亿元、462.5 万㎡ → 2026年1—11月 49 宗、177.0 亿元、261.7 万㎡（宗数 −21%、金额 −24%、建面 −43%）。注：2025 全年 147 宗、671.3 亿元（其中 12 月单月集中成交 85 宗、438.2 亿元），跨年比较须用同期口径。"),
        ("溢价：", "2026年1—11月溢价地块 8 宗（16.3%），2025年同期 6 宗（9.7%）；平均溢价率 26.8%→26.7%；最高为绿城 P(2026)133号（+62.27%）。"),
        ("结构：", "2026年含住宅用地成交金额前三：武昌 170.4 亿、经开 144.5 亿、东湖高新区 121.8 亿（2025年以来累计）。"),
    ], size=9.4, space_after=4)
    add_footer(s, "数据来源：武汉市自然资源和城乡建设局成交信息表、中国土地市场网成交公示；含住宅用途地块（纯住宅+住宅兼商业+其他含住宅）")


# =========================================================
# 09 房企投资布局
# =========================================================
def s09():
    s = new_slide("03 房企投资布局 · 谁在拿地", "地方平台托底、全国性房企抢核心：武汉城建集团 134.5 亿元居首，绿城单宗 62.27% 溢价拿地")
    picture_fit(s, CHARTS / "08_房企拿地排名.png", 0.45, 1.55, 7.6, 4.9)
    bullets(s, 3.0, 6.45, 5.2, 0.5, [], size=9)
    bullets(s, 8.2, 1.62, 4.6, 5.2, [
        ("平台托底：", "武汉城建集团 134.5 亿元/5 宗、江夏城更集团 50.9 亿元/15 宗、湖北省五八农场 44.0 亿元/12 宗、经开新程 24.5 亿元/6 宗 —— 底价拿地、稳定土地市场。"),
        ("全国性房企：", "招商蛇口 34.1 亿元/6 宗、保利发展 24.0 亿元/3 宗、华润置地 9.0 亿元、绿城中国 14.9 亿元（P(2026)133号，溢价 62.27%）。"),
        ("本地深耕：", "湖北天创 16.9 亿元/5 宗（含 091 号 5.87 亿元）、汉成置业 7.4 亿元、鼎源地产、湖北清能等。"),
        ("启示：", "2026 年高溢价地块的买家以“全国性房企+本地实力民企”为主，平台公司仅托底不追高。"),
    ], size=10.5, space_after=6)
    add_footer(s, "数据来源：武汉市自然资源和城乡建设局成交信息表、中国土地市场网；集团归属为规则化映射，未识别集团归属的项目公司计入“其他”（109宗、322.5亿元）")


# =========================================================
# 10 光谷市场研究
# =========================================================
def s10():
    s = new_slide("04 光谷市场研究 · 土地与住宅分化", "光谷成交 +225%，但套均 125.5→119.6 ㎡、3 月集中网签占 25.4%：放量≠改善热")
    picture_fit(s, CHARTS / "09_土地与住宅市场对比.png", 0.45, 1.55, 8.5, 5.2)
    bullets(s, 9.1, 1.62, 3.7, 5.2, [
        ("住宅：", "东湖高新区 2026年1—11月成交 190.8 万㎡（+225.0%）、15,958 套、份额 20.3%；其中 3 月单月 4,046 套（占 25.4%），套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡ —— 放量集中于 3 月、套均下降，低密改善需求未被数据证实；购房者类型无法由成交统计识别。"),
        ("土地：", "2026年含住宅用地 7 宗、38.1 亿元，其中 6 宗溢价：P(2026)032号 +20.96%、063号 +48.92%、091号 +33.14%、132号 +12.37%、133号 +62.27%、048号 +0.75%。"),
        ("楼面价：", "从 P(2026)064号 4,978 元/㎡ 到 P(2026)133号 16,504 元/㎡；091号 8,737 元/㎡ 处于中位。"),
        ("供需：", "2025年以来东湖高新区含住宅用地规划建面 199.1 万㎡，对同期住宅成交（259.2 万㎡）之比为 0.77；供给与去化总体匹配，但 2027 年高价地集中入市将抬升竞争。"),
    ], size=10.0, space_after=5)
    add_footer(s, "数据来源：武汉市住房和城市更新局、武汉市自然资源和城乡建设局、中国土地市场网；季度分面图：柱=含住宅用地成交金额，线=商品住房成交面积")


# =========================================================
# 11 目标地块
# =========================================================
def s11():
    s = new_slide("05 目标地块 · P(2026)091号", "P(2026)091号：7家房企、66轮竞价、33.14%溢价，湖北天创以 8,737 元/㎡ 竞得")
    # 左表
    data = [
        ["地块指标", "数值"],
        ["所属区域", "东湖高新区（光谷中心城北）"],
        ["地块位置", "光谷三路以东、三星巷以南、九峰一路以北"],
        ["土地用途", "住宅（普通商品住房，70年）"],
        ["土地面积", "44,760 ㎡"],
        ["规划建筑面积", "67,140 ㎡"],
        ["容积率", "1.5"],
        ["起始价（起始楼面价）", "44,060 万元（6,562 元/㎡）"],
        ["成交价（成交楼面价）", "58,660 万元（8,737 元/㎡）"],
        ["溢价率", "33.14%"],
        ["竞得企业", "湖北天创房地产开发集团有限公司"],
        ["竞买企业 / 轮次", "7 家 / 66 轮"],
        ["成交时间", "2026-10-16"],
    ]
    add_table(s, 0.55, 1.6, 6.6, 5.15, data, col_widths=[1.7, 3.5], font_size=10.5, header_size=10.5)
    # 右侧：要点 + 竞价
    tb(s, 7.5, 1.6, 5.3, 0.3, "竞价过程与参考指标", size=12.5, bold=True, color=NAVY)
    bullets(s, 7.5, 1.98, 5.3, 2.6, [
        ("参与企业：", "宝业集团、四川邦泰、厦门建发、保利集团、招商局集团、十堰汉成集团等 7 家。"),
        ("竞价：", "66 轮，成交总价较起始价高 14,600 万元，溢价率 33.14%，为 2026 年光谷溢价第三高（次于 133 号 62.27%、063 号 48.92%）。"),
        ("复算校验：", "58,660×10,000÷67,140 = 8,736.97 元/㎡；(58,660−44,060)÷44,060 = 33.14%，与官方报道一致。"),
    ], size=10.8, space_after=6)
    kpi_card(s, 7.5, 4.75, 2.55, 1.05, "8,737 元/㎡", "成交楼面价（起始 6,562 元/㎡）")
    kpi_card(s, 10.2, 4.75, 2.58, 1.05, "39.8%", "地价房价比（按22,000元/㎡售价）")
    kpi_card(s, 7.5, 5.92, 2.55, 1.05, "1.5", "容积率（低密改善）")
    kpi_card(s, 10.2, 5.92, 2.58, 1.05, "67,140 ㎡", "规划建面（可售约 63,731㎡）")
    add_footer(s, "数据来源：武汉市自然资源和城乡建设局《武汉土地拍卖5宗地块全部成交》（2026-10-17）、中指研究院（2026-10-16）、中国土地市场网成交公示")


# =========================================================
# 12 地块周边配套
# =========================================================
def s12():
    s = new_slide("05 目标地块 · 区位与配套", "光谷中心城北核心：距地铁11号线光谷生物园站约0.5公里，3公里内商业、医疗、教育配套齐备")
    cards = [
        ("交通", "地铁", ["地铁11号线光谷生物园站约 0.5 km", "光谷三路、高新大道、九峰一路等主干道环绕", "距光谷中心城核心商圈约 2—3 km"], TEAL),
        ("教育", "学校", ["光谷第二十一小学", "华中师范大学武汉新城实验初级中学", "光谷中心幼儿园、光谷十六小等（3km内）"], NAVY),
        ("医疗", "医院", ["华中科技大学同济医院（光谷院区）", "光谷同济医院等三甲医疗资源", "位于光谷中心城医疗配套核心区"], TEAL),
        ("商业与生态", "生活", ["武汉大悦城购物中心", "鸡公山公园、楚云亭等 41 个公园景点", "周边居住氛围浓厚，配套成熟"], NAVY),
    ]
    for i, (t1, t2, its, col) in enumerate(cards):
        cx = 0.55 + (i % 2) * 3.12
        cy = 1.62 + (i // 2) * 2.62
        rect(s, cx, cy, 2.98, 2.45, fill=PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
        rect(s, cx, cy, 2.98, 0.08, fill=col)
        tb(s, cx + 0.14, cy + 0.16, 2.7, 0.3, t1 + "｜" + t2, size=12.5, bold=True, color=NAVY)
        bullets(s, cx + 0.12, cy + 0.55, 2.78, 1.8, its, size=10, space_after=3, marker="•  ", marker_color=col)
    # 右侧：配套小结 & 3km 生活圈
    rect(s, 6.85, 1.62, 5.93, 5.1, fill=LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
    tb(s, 7.05, 1.78, 5.5, 0.32, "3 公里生活圈：光谷中心城“配套兑现度最高”的板块之一", size=12.5, bold=True, color=NAVY)
    bullets(s, 7.05, 2.25, 5.5, 4.3, [
        ("板块定位：", "光谷中心城北板块处于发展阶段，规划利好较多，交通便利，邻近地铁11号线，多条公交线路环绕。"),
        ("生活配套：", "3 km 范围内聚集光谷第二十一小学、华中师范大学武汉新城实验初级中学、同济医院光谷院区、武汉大悦城等；周边公园景点 41 个。"),
        ("客群基础：", "光谷中心城及周边产业园区（光电子信息、生物医药、数字经济）就业人口持续导入，2026年光谷住宅成交占全市 20.3%。"),
        ("产品含义：", "配套成熟+低容积率（1.5）→ 适合打造“115—175㎡ 改善型洋房+叠拼”，以产品力支撑区域价格上限。"),
    ], size=10.6, space_after=6)
    add_footer(s, "数据来源：中指研究院《最高溢价率33%!武汉3宗宅地收金15.13亿元》（2026-10-16）；武汉地铁11号线公开信息")


# =========================================================
# 13 竞品分析
# =========================================================
def s13():
    s = new_slide("06 竞品分析 · 光谷中心城", "竞品主力总价 145—415 万元：22,000 元/㎡ 定价需靠低密产品力支撑")
    picture_fit(s, CHARTS / "10_光谷地块竞品定位.png", 0.4, 1.52, 8.2, 5.05)
    data = [
        ["项目", "产品", "面积(㎡)", "均价(元/㎡)", "状态"],
        ["深业·翠微谷", "高层/大平层", "125-240", "15,500", "在售"],
        ["中建壹品·汉韵公馆", "高层（带装修）", "171-191", "19,000-19,500", "尾盘"],
        ["香港置地·元庐", "小高层/大平层", "168-188", "18,800", "在售"],
        ["光谷交通招商·天青府", "高层（毛坯）", "107-154", "16,800", "在售"],
        ["中建壹品·光谷元著", "多层/小高层", "100-157", "14,500", "在售"],
        ["城投南山长投·领峯", "高层/大平层", "107-189", "12,000-13,500", "在售"],
        ["中粮·光谷祥云", "叠拼", "163-164", "28,350", "尾盘"],
        ["光谷·鼎正悦府", "洋房/小高层", "108-125", "17,500", "售完"],
    ]
    add_table(s, 8.75, 1.6, 4.05, 3.6, data, col_widths=[1.35, 0.95, 0.75, 0.95, 0.6], font_size=7.8, header_size=7.8)
    bullets(s, 8.75, 5.3, 4.05, 1.7, [
        ("价格锚：", "在售高层/大平层 12,000—19,500 元/㎡；叠拼 28,350 元/㎡（中粮祥云）。"),
        ("091 定价：", "22,000 元/㎡ 高于大多数竞品，需以 1.5 容积率 + 洋房/叠拼产品力实现溢价。"),
    ], size=9.2, space_after=3)
    add_footer(s, "数据来源：房天下、安居客、吉屋、链家公开报价（2026年11—12月）；气泡大小=总价区间中值；价格为参考均价，具体一房一价")


# =========================================================
# 14 产品定位
# =========================================================
def s14():
    s = new_slide("06 产品定位 · 面积段与价格带", "产品定位：115—175㎡ 低密洋房+叠拼，加权均价 21,970 元/㎡ 承接光谷改善客群")
    data = [
        ["产品", "户型面积(㎡)", "套数", "产品面积(㎡)", "面积占比", "均价(元/㎡)", "销售收入(万元)", "定位"],
        ["洋房 A（三房）", "115", "222", "25,530", "40.1%", "21,000", "53,613", "首改，总价约 242 万元"],
        ["洋房 B（四房）", "143", "157", "22,451", "35.2%", "22,000", "49,392", "改善，总价约 315 万元"],
        ["叠拼/大平层 C", "175", "90", "15,750", "24.7%", "23,500", "37,013", "再改，总价约 411 万元"],
        ["合计", "—", "469", "63,731", "100%", "21,970", "140,018", "可售面积系数 94.9%"],
    ]
    add_table(s, 0.55, 1.62, 12.25, 2.9, data, col_widths=[1.3, 1.0, 0.7, 1.1, 0.9, 1.0, 1.2, 2.0], font_size=9.5, header_size=9.5, highlight_rows=[4])
    bullets(s, 0.55, 4.75, 6.0, 2.1, [
        ("定位逻辑：", "1.5 容积率 + 光谷中心城核心 → 不做高密高层，以洋房（115/143㎡）+ 叠拼/大平层（175㎡）承接光谷改善与产业高管客群。"),
        ("价格逻辑：", "洋房 A/B 分别较板块在售高层/大平层（12,000—19,500 元/㎡）高约 8%—83%，靠得房率、低密与产品代际（第四代住宅）支撑。"),
        ("总价控制：", "115㎡ 三房总价约 242 万元，是竞品集中段（145—246 万元）的上沿，可承接部分首改客群。"),
    ], size=10.5, space_after=5)
    bullets(s, 6.85, 4.75, 5.95, 2.1, [
        ("对标：", "中建壹品·汉韵公馆 171—191㎡ 带装修 19,000—19,500 元/㎡；香港置地·元庐 168—188㎡ 18,800 元/㎡；中粮·光谷祥云叠拼 28,350 元/㎡。"),
        ("风险点：", "22,000 元/㎡ 的洋房/叠拼均价高于在售大平层约 13%—17%，需要样板区与产品力（得房率、精装标准、社区配套）验证。"),
        ("去化参照：", "光谷·鼎正悦府 108—125㎡ 洋房/小高层网签去化约 99%，说明 120㎡ 左右低密产品在该板块去化速度较好。"),
    ], size=10.5, space_after=5)
    add_footer(s, "数据来源：项目测算模型 02_产品配置；竞品价格见前页；总价=户型面积×均价，未计折扣")


# =========================================================
# 15 项目经济测算
# =========================================================
def s15():
    s = new_slide("07 项目经济测算 · 基准情景", "基准测算：销售收入 14.0 亿元、净利率 11.0%、全投资 IRR 9.6% —— 可投，但安全边际仅约 3,700 元/㎡")
    kpi_card(s, 0.55, 1.6, 2.95, 1.08, "140,018 万元", "销售收入（可售 63,731㎡ × 21,970 元/㎡）")
    kpi_card(s, 3.63, 1.6, 2.95, 1.08, "119,405 万元", "总成本费用（含财务费用）")
    kpi_card(s, 6.71, 1.6, 2.95, 1.08, "15,460 万元", "净利润（含所得税 5,153 万元）")
    kpi_card(s, 9.79, 1.6, 3.0, 1.08, "11.0%", "销售净利率（行业门槛 ≥10%）", value_color=GOLD)
    kpi_card(s, 0.55, 2.8, 2.95, 1.08, "9.6%", "全投资 IRR（税后）", value_color=GOLD)
    kpi_card(s, 3.63, 2.8, 2.95, 1.08, "13.1%", "资本金 IRR（税后）")
    kpi_card(s, 6.71, 2.8, 2.95, 1.08, "2,835 万元", "全投资 NPV（税后，折现率 8%）")
    kpi_card(s, 9.79, 2.8, 3.0, 1.08, "18,295 元/㎡", "保本销售均价（税前利润=0）")
    picture_fit(s, CHARTS / "12_成本结构.png", 0.35, 4.02, 6.95, 3.0)
    bullets(s, 7.35, 4.02, 5.4, 3.0, [
        ("成本结构：", "土地 58,660 万元占总成本 49.1%，建安 25.3%，其他 8.4%，营销管理 5.9%，税费 8.2%，财务费用 3.1%。"),
        ("收益：", "税前利润 20,613 万元、所得税 5,153 万元、净利润 15,460 万元；成本利润率 13.0%。"),
        ("安全边际：", "基准售价高出保本售价 3,675 元/㎡（+20%）；实现 10% 净利率需售价 21,562 元/㎡，距离基准仅 408 元/㎡。"),
        ("资金：", "峰值资金需求 94,916 万元，峰值贷款余额 57,917 万元（额度 59,366 万元），静态回收期约 35 个月（自拿地起）。"),
    ], size=10.3, space_after=5)
    add_footer(s, "数据来源：06_Financial_Model 动态测算模型（01—07 表）；参数为教学假设（建安 4,500 元/㎡、其他 1,500 元/㎡、营销 5%、税费 7%、所得税 25%、自有资金 40%、贷款利率 4.5%）")


# =========================================================
# 16 风险敏感性分析
# =========================================================
def s16():
    s = new_slide("08 风险敏感性分析", "敏感性：售价每降 2,000 元/㎡ 净利率约降 5.5 个百分点；建安每 +500 元/㎡ 净利率 −1.8 个百分点")
    picture_fit(s, CHARTS / "11_敏感性热力图.png", 0.45, 1.55, 7.6, 4.7)
    data = [
        ["情景", "售价", "建安", "周期", "净利率", "全投资IRR"],
        ["悲观", "−10%", "+10%", "36月", "2.7%", "3.3%"],
        ["基准", "0", "0", "24月", "11.0%", "9.6%"],
        ["乐观", "+10%", "−5%", "18月", "16.9%", "16.5%"],
    ]
    add_table(s, 8.25, 1.65, 4.5, 1.85, data, col_widths=[0.7, 0.7, 0.65, 0.7, 0.85, 0.95], font_size=9.5, header_size=9.5, highlight_rows=[2])
    bullets(s, 8.25, 3.75, 4.5, 3.2, [
        ("价格风险：", "22,000→20,000 元/㎡（−9%）净利率由 11.1% 降至 5.6%；18,000 元/㎡ 时净利率 −1.1%（亏损）。"),
        ("成本风险：", "建安 4,500→5,500 元/㎡（+22%）净利率由 11.1% 降至 7.5%（22,000 元/㎡ 售价下）。"),
        ("情景：", "悲观情景（售价−10%、建安+10%、36个月去化）净利率仅 2.7%、IRR 3.3%，基本不可投；乐观情景净利率 16.9%、IRR 16.5%。"),
        ("结论：", "项目对售价高度敏感，锁定 21,500 元/㎡ 以上售价与 24 个月内去化是投资成立的前提。"),
    ], size=10.2, space_after=5)
    add_footer(s, "数据来源：06_Financial_Model 08_敏感性分析（矩阵为公式联动；三情景由月度现金流引擎测算，所得税期末清缴）")


# =========================================================
# 17 销售制度影响
# =========================================================
def s17():
    s = new_slide("09 销售制度影响 · 现房销售新政", "现房销售新政的代价：回款后移约 10 个月、利息增加 2,033 万元并需追加资本金 4,800 万元，全投资 IRR 由 9.6% 降至 6.9%")
    data = [
        ["指标", "① 封顶后预售（基准）", "② 现房销售", "③ 封顶预售+回款延迟3月"],
        ["销售启动时点", "第 21 月（结构封顶后）", "第 31 月（竣工验收后）", "第 21 月（签约同①）"],
        ["回款节奏", "当月 40% + 次月 60%", "签约当月 100%", "整体滞后 3 个月"],
        ["财务费用（利息）", "3,659 万元", "5,692 万元", "4,322 万元"],
        ["峰值贷款余额", "57,917 万元", "59,366 万元（触顶）", "59,366 万元（触顶）"],
        ["追加资本金（资金缺口）", "—", "4,800 万元", "5,351 万元"],
        ["峰值资金需求", "94,916 万元", "98,944 万元", "101,054 万元"],
        ["静态投资回收期", "35 个月", "44 个月", "38 个月"],
        ["全投资 IRR（税后）", "9.6%", "6.9%", "8.4%"],
        ["资本金 IRR（税后，含追加资本金）", "13.1%", "8.6%", "11.0%"],
        ["销售净利率", "11.0%", "9.9%", "10.7%"],
    ]
    add_table(s, 0.55, 1.58, 12.25, 4.35, data, col_widths=[2.1, 2.3, 2.2, 2.3], font_size=9.4, header_size=9.4, align_center_cols=[1, 2, 3])
    bullets(s, 0.55, 6.02, 12.2, 1.05, [
        ("政策：", "2026-09-30 武汉《实施意见》——8月28日后新出让土地的商品住房项目优先选择现房销售，预售项目需达到封顶要求并强化预售资金监管。"),
        ("含义：", "同一块地、同一售价，仅因销售制度不同，全投资 IRR 相差 2.8 个百分点、资本金 IRR 相差 4.5 个百分点；开发贷额度（59,366 万元）用尽后现房情景需追加资本金约 4,800 万元、延迟回款情景约 5,351 万元（已计入资本金 IRR）；现房情景全投资 IRR 回到 8% 需售价约 22,800 元/㎡——须通过产品溢价或融资结构优化对冲。"),
    ], size=9.8, space_after=3)
    add_footer(s, "数据来源：06_Financial_Model 06_现金流量（三情景月度现金流引擎）、08_敏感性分析 第三部分；现房销售政策见武汉市住房和城市更新局 2026-09-30 通知")


# =========================================================
# 18 投资研判
# =========================================================
def s18():
    s = new_slide("10 投资研判 · 核心风险与建议", "投资研判：基准情景可投、安全边际偏薄；若现房销售 IRR 跌破 8% 门槛，建议以产品溢价与融资结构对冲")
    # 左：核心风险
    tb(s, 0.55, 1.58, 6.0, 0.3, "核心风险（按影响程度排序）", size=13, bold=True, color=NAVY)
    risks = [
        ("售价不达预期（高）", "22,000 元/㎡ 高于在售高层/大平层 12,000—19,500 元/㎡，且缺乏客户支付意愿证据；售价 −2,000 元/㎡ 净利率降至约 5.6%。"),
        ("现房销售制度（高）", "回款后移约 10 个月，利息 +2,033 万元、需追加资本金约 4,800 万元，全投资 IRR 9.6% → 6.9%、资本金 IRR 13.1% → 8.6%，低于 8% 门槛。"),
        ("去化速度（中）", "2026 年光谷成交高基数（月均 17.3 万㎡），2027 年多宗高地价项目集中入市，竞争加剧。"),
        ("成本上升（中）", "建安每 +500 元/㎡ 净利率 −1.8 个百分点；精装标准与地下工程易超支。"),
    ]
    y = 1.95
    for i, (t, d) in enumerate(risks):
        rect(s, 0.55, y, 6.0, 1.08, fill=PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
        rect(s, 0.55, y, 0.08, 1.08, fill=RED if i < 2 else GOLD)
        tb(s, 0.78, y + 0.08, 5.6, 0.3, t, size=11.5, bold=True, color=NAVY)
        tb(s, 0.78, y + 0.42, 5.65, 0.62, d, size=10, color=GREY, line_spacing=1.1)
        y += 1.18
    # 右：进一步研究建议
    tb(s, 6.85, 1.58, 5.95, 0.3, "进一步研究建议", size=13, bold=True, color=NAVY)
    bullets(s, 6.85, 1.98, 5.95, 3.3, [
        ("客户与产品：", "开展光谷改善客群问卷/深访，测试 115—175㎡ 洋房、叠拼的产品接受度与价格敏感度（目标验证 21,500 元/㎡ 以上售价）。"),
        ("竞品监测：", "跟踪深业·翠微谷、中建壹品·光谷元著等竞品的月度去化与折扣，建立周度价格监测表。"),
        ("制度应对：", "测算“合作拿地、降低自有资金比例、开发贷前置、分期开发”等方案对现房情景 IRR 的改善幅度。"),
        ("精细化测算：", "以项目所在区实际税费政策（增值税预征、土增税清算、预售资金监管比例）替换简化税率，重做稅后 IRR。"),
    ], size=10.6, space_after=6)
    # 右下：结论条
    rect(s, 6.85, 5.35, 5.95, 1.5, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
    tb(s, 7.05, 5.45, 5.6, 0.3, "投资结论", size=12, bold=True, color=GOLD)
    tb(s, 7.05, 5.78, 5.6, 1.0,
       "中性偏积极：封顶后预售、22,000 元/㎡ 售价下项目可投（IRR 9.6%）；若现房销售成为硬约束，全投资 IRR 要回到 8% 需售价约 22,800 元/㎡（反推临界值 22,772 元/㎡，其他条件不变），否则不建议按 33.14% 溢价水平拿地。",
       size=10.5, color=WHITE, line_spacing=1.14)
    add_footer(s, "数据来源：项目全流程研究（01_Raw_Data—08_Report）；本页结论基于公开数据与教学假设，不构成投资建议")


def main():
    build_extra_charts()
    for fn in [s01, s02, s03, s04, s05, s06, s07, s08, s09, s10, s11, s12, s13, s14, s15, s16, s17, s18]:
        fn()
    out_pptx = REPORT / "武汉住宅市场区域分化与光谷中心城投资机会研究_P2026_091号地块.pptx"
    prs.save(out_pptx)
    print("PPT saved:", out_pptx, "slides:", len(prs.slides))
    # 导出 PDF（LibreOffice）
    import shutil as _sh
    soffice = _sh.which("soffice") or next((x for x in [
        "C:/Program Files/LibreOffice/program/soffice.exe", "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
        "/usr/bin/soffice", "/opt/libreoffice/program/soffice"] if Path(x).exists()), None)
    if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(REPORT), str(out_pptx)],
                       check=True, timeout=300)
    else:
        print("未找到 LibreOffice，跳过 PDF 导出（可手动用 PowerPoint 另存为 PDF）")
    pdf = out_pptx.with_suffix(".pdf")
    print("PDF:", pdf, pdf.exists())


if __name__ == "__main__":
    main()