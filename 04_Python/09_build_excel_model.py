# -*- coding: utf-8 -*-
"""
09_build_excel_model.py
任务06：Excel 房地产投资动态测算模型
输出：06_Financial_Model/武汉光谷091地块投资动态测算模型.xlsx
工作表：01_项目参数 / 02_产品配置 / 03_开发成本 / 04_销售计划 / 05_资金计划 /
        06_现金流量（三种销售制度情景的月度现金流引擎）/ 07_投资收益 / 08_敏感性分析 / 09_决策看板

说明：所有蓝色字体单元格为可调输入参数；其余为公式（由 LibreOffice 重算后写入缓存值）。
"""
import subprocess
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "06_Financial_Model"
OUT_DIR.mkdir(exist_ok=True)
OUT_RAW = OUT_DIR / "_model_raw.xlsx"
OUT_FINAL = OUT_DIR / "武汉光谷091地块投资动态测算模型.xlsx"

# ---------------- 基础参数（与模型输入保持一致，用于 Python 引擎校验/三情景测算） ----------------
AREA = 44760
GFA = 67140
LAND = 58660.0
START_PRICE = 44060.0
BUILD_UNIT = 4500.0
OTHER_UNIT = 1500.0
MKT_RATE = 0.05
VAT_RATE = 0.05
LVT_RATE = 0.02
CIT_RATE = 0.25
EQUITY_RATIO = 0.40
LOAN_RATE = 0.045
DISC_RATE = 0.08
START_CONSTR = 1
TOP_OUT = 20
COMPLETE = 28
SALES_MONTHS = 24
START_PRESALE = 21
START_CASH = 31
DELAY = 3
DP_RATIO = 0.40
MORTGAGE_RATIO = 0.60
T = 60

PRODUCTS = [
    ("洋房A（三房）", 115, 222, 21000, "115㎡三房两厅两卫，面向光谷产业客群首改"),
    ("洋房B（四房）", 143, 157, 22000, "143㎡四房两厅两卫，面向核心区改善家庭"),
    ("叠拼/大平层C", 175, 90, 23500, "175㎡大平层/叠拼，低密稀缺产品，承接溢价款"),
]
SALE_AREA = sum(p[1] * p[2] for p in PRODUCTS)             # 63,731 ㎡
TOTAL_REV = sum(p[1] * p[2] * p[3] for p in PRODUCTS) / 10000  # 万元
WPRICE = TOTAL_REV * 10000 / SALE_AREA

BUILD_TOTAL = BUILD_UNIT * GFA / 10000
OTHER_TOTAL = OTHER_UNIT * GFA / 10000
INVEST_TOTAL = LAND + BUILD_TOTAL + OTHER_TOTAL
EQUITY = INVEST_TOTAL * EQUITY_RATIO
LOAN_CAP = INVEST_TOTAL - EQUITY

W24 = np.array([5, 7, 8, 9, 9, 8, 7, 6, 5, 4.5, 4, 3.5, 3, 3, 3, 2.5, 2.5, 2.5, 2, 2, 1.5, 1.5, 1.5, 1], dtype=float)
W24 = W24 / W24.sum()

W27 = np.array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 12, 12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1.5, 1, 0.5], dtype=float)
W27 = np.round(W27 / W27.sum(), 6)
W27[-1] = round(1.0 - W27[:-1].sum(), 6)

# ---------------- 样式 ----------------
C_DARK = "1F3864"
C_MID = "2E86AB"
C_LIGHT = "D9E2F3"
C_INPUT = "0000FF"
C_WARN = "C00000"

F_TITLE = Font(name="等线", size=14, bold=True, color=C_DARK)
F_SEC = Font(name="等线", size=11, bold=True, color=C_DARK)
F_HDR = Font(name="等线", size=10, bold=True, color="FFFFFF")
F_B = Font(name="等线", size=10, bold=True)
F_N = Font(name="等线", size=10)
F_IN = Font(name="等线", size=10, color=C_INPUT, bold=True)
F_NOTE = Font(name="等线", size=9, color="666666", italic=True)

FILL_SEC = PatternFill("solid", fgColor=C_LIGHT)
FILL_HDR = PatternFill("solid", fgColor=C_DARK)
FILL_HDR2 = PatternFill("solid", fgColor=C_MID)
FILL_SUM = PatternFill("solid", fgColor="FFF2CC")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_WAN = "#,##0.00"
FMT_WAN0 = "#,##0"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_INT = "#,##0"
FMT_X = "0.00"


def title(ws, cell, text):
    ws[cell] = text
    ws[cell].font = F_TITLE
    ws.row_dimensions[ws[cell].row].height = 24


def section(ws, row, text, ncols=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SEC
    for j in range(1, ncols + 1):
        ws.cell(row=row, column=j).fill = FILL_SEC
        ws.cell(row=row, column=j).border = BORDER


def header_row(ws, row, values, start_col=1, fill=FILL_HDR):
    for j, v in enumerate(values):
        c = ws.cell(row=row, column=start_col + j, value=v)
        c.font = F_HDR
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER


# =========================================================================
# Python 引擎（与 Excel 公式同口径；用于三情景测算与交叉校验）
# =========================================================================
def rescale_curve(w, n):
    c = np.cumsum(w) / np.sum(w)
    mid = (np.arange(1, len(w) + 1) - 0.5) / len(w)
    q = (np.arange(1, n + 1) - 0.5) / n
    cq = np.interp(q, mid, c)
    nw = np.diff(np.concatenate([[0], cq]))
    nw = np.clip(nw, 0, None)
    return nw / nw.sum()


def irr_monthly(cfs, lo=-0.9, hi=0.5):
    cfs = np.asarray(cfs, dtype=float)
    f = lambda r: np.sum(cfs / (1 + r) ** np.arange(len(cfs)))
    grid = np.linspace(lo, hi, 800)
    vals = np.array([f(g) for g in grid])
    roots = []
    for i in range(len(grid) - 1):
        if vals[i] == 0:
            roots.append(grid[i])
        elif vals[i] * vals[i + 1] < 0:
            a, b = grid[i], grid[i + 1]
            for _ in range(200):
                mid = (a + b) / 2
                if f(a) * f(mid) <= 0:
                    b = mid
                else:
                    a = mid
            roots.append((a + b) / 2)
    if not roots:
        return None
    # 取最接近 0 的正根/最合理根：优先正根中最小者，否则取最大根
    pos = [r for r in roots if r > 0]
    return min(pos) if pos else max(roots)


def run_engine(price_mult=1.0, cost_mult=1.0, sales_months=24, mode="presale", delay=0, Tn=T):
    price = WPRICE * price_mult
    build = BUILD_TOTAL * cost_mult
    w = rescale_curve(W24, sales_months) if sales_months != 24 else W24.copy()
    start = START_CASH if mode == "cash" else START_PRESALE
    rev = np.zeros(Tn + 1)
    for k in range(sales_months):
        t = start + k
        if t <= Tn:
            rev[t] = SALE_AREA * w[k] * price / 10000
    cash_in = np.zeros(Tn + 1)
    for t in range(Tn + 1):
        if mode == "presale":
            cash_in[t] = DP_RATIO * rev[t] + (MORTGAGE_RATIO * rev[t - 1] if t > 0 else 0)
        elif mode == "cash":
            cash_in[t] = rev[t]
        elif mode == "delay":
            cash_in[t] = (DP_RATIO * rev[t - delay] if t >= delay else 0) + (MORTGAGE_RATIO * rev[t - delay - 1] if t >= delay + 1 else 0)

    land_v = np.zeros(Tn + 1); land_v[0] = LAND
    build_v = np.zeros(Tn + 1); other_v = np.zeros(Tn + 1)
    for i, wt in enumerate(W27):
        t = i + 1
        if t <= Tn:
            build_v[t] = build * wt
            other_v[t] = OTHER_TOTAL * wt
    mkt = rev * MKT_RATE
    tax = rev * (VAT_RATE + LVT_RATE)
    op = cash_in - land_v - build_v - other_v - mkt - tax
    cum_op = np.cumsum(op)

    loan_bal = np.zeros(Tn + 1); cash_bal = np.zeros(Tn + 1); interest = np.zeros(Tn + 1)
    draw = np.zeros(Tn + 1); repay = np.zeros(Tn + 1); dist = np.zeros(Tn + 1); eq_in = np.zeros(Tn + 1)
    topup = np.zeros(Tn + 1)   # 追加资本金：开发贷额度用尽后的资金缺口 → 股东追加投入（不再允许无成本负现金）
    eq_in[0] = EQUITY
    eq_cf = np.zeros(Tn + 1)
    for t in range(Tn + 1):
        init_loan = loan_bal[t - 1] if t > 0 else 0
        init_cash = cash_bal[t - 1] if t > 0 else 0
        interest[t] = init_loan * LOAN_RATE / 12
        avail = init_cash + eq_in[t] + op[t] - interest[t]
        if avail < 0:
            draw[t] = min(-avail, max(0, LOAN_CAP - init_loan))
            repay[t] = 0
        else:
            repay[t] = min(avail, init_loan)
            draw[t] = 0
        loan_bal[t] = init_loan + draw[t] - repay[t]
        if avail > 0 and loan_bal[t] == 0:
            dist[t] = avail - repay[t]
        gap = max(0.0, -(avail + draw[t] - repay[t]))
        if gap > 0:
            topup[t] = gap
            eq_in[t] += gap
        cash_bal[t] = avail + draw[t] + topup[t] - repay[t] - dist[t]
        eq_cf[t] = dist[t] - eq_in[t]

    rev_tot = rev.sum()
    pretax = rev_tot - LAND - build - OTHER_TOTAL - rev_tot * MKT_RATE - rev_tot * (VAT_RATE + LVT_RATE) - interest.sum()
    cit = max(0, pretax) * CIT_RATE
    net = pretax - cit
    # 税后口径：企业所得税在计算期末一次性扣除（与 Excel 辅助行同口径）
    op_at = op.copy(); op_at[Tn] -= cit
    eq_at = eq_cf.copy(); eq_at[Tn] -= cit
    cum_at = np.cumsum(op_at)
    r_m = (1 + DISC_RATE) ** (1 / 12) - 1
    npv = np.sum(op_at / (1 + r_m) ** np.arange(Tn + 1))
    irr_u = irr_monthly(op_at)
    irr_e = irr_monthly(eq_at)
    return {
        "收入": rev_tot, "利息": interest.sum(), "税前利润": pretax, "所得税": cit, "净利润": net,
        "净利率": net / rev_tot, "峰值资金需求": -min(0, cum_op.min()), "峰值贷款": loan_bal.max(),
        "追加资本金": topup.sum(),
        "全投资IRR": (1 + irr_u) ** 12 - 1 if irr_u is not None else None,
        "资本金IRR": (1 + irr_e) ** 12 - 1 if irr_e is not None else None,
        "NPV": npv, "static_payback": int(np.argmax(cum_at >= 0)) if (cum_at >= 0).any() else None,
    }


# =========================================================================
# 工作簿
# =========================================================================
wb = Workbook()

# ------------------------------------------------------------------ 01
ws1 = wb.active
ws1.title = "01_项目参数"
title(ws1, "A1", "01 项目参数｜武汉光谷中心城 P(2026)091 号地块")
ws1["A2"] = "说明：蓝色字体为可调输入参数（教学/可研假设，需以调研校准）；黑色为公式；金额单位：万元（另注明除外）。"
ws1["A2"].font = F_NOTE

section(ws1, 4, "一、地块基本信息（官方公开数据）", 5)
header_row(ws1, 5, ["参数", "数值", "单位", "说明"], 1, FILL_HDR2)
rows1 = [
    ("地块编号", "P(2026)091号", "—", "东湖新技术开发区光谷三路以东、三星巷以南、九峰一路以北", "text"),
    ("土地面积", 44760, "㎡", "建设用地面积", "input"),
    ("规划建筑面积", 67140, "㎡", "计容建筑面积", "input"),
    ("容积率", "=B8/B7", "—", "规划建面÷土地面积，公开报道 1.5", "formula1"),
    ("土地成交价", 58660, "万元", "2026-10-16 成交，湖北天创房地产开发集团有限公司", "input"),
    ("起始价", 44060, "万元", "出让起始总价", "input"),
    ("成交楼面价", "=B10*10000/B8", "元/㎡", "复算：58,660×10,000÷67,140 = 8,736.97", "formula2"),
    ("溢价率", "=B10/B11-1", "%", "(成交价−起始价)÷起始价 = 33.14%", "pct2"),
]
r = 6
for name, val, unit, note, kind in rows1:
    ws1.cell(row=r, column=1, value=name).font = F_N
    c = ws1.cell(row=r, column=2, value=val)
    ws1.cell(row=r, column=3, value=unit).font = F_N
    ws1.cell(row=r, column=4, value=note).font = F_NOTE
    if kind == "input":
        c.font = F_IN; c.number_format = FMT_INT
    elif kind == "text":
        c.font = F_N
    elif kind == "formula1":
        c.font = F_N; c.number_format = "0.00"
    elif kind == "formula2":
        c.font = F_N; c.number_format = "#,##0.00"
    elif kind == "pct2":
        c.font = F_N; c.number_format = FMT_PCT2
    for j in range(1, 5):
        ws1.cell(row=r, column=j).border = BORDER
    r += 1

section(ws1, 15, "二、成本与税费参数（教学假设，需调研校准）", 5)
header_row(ws1, 16, ["参数", "数值", "单位", "说明"], 1, FILL_HDR2)
rows2 = [
    ("建安成本", 4500, "元/㎡规划建面", "含主体、安装、装修、景观等（假设精装交付）", "input"),
    ("其他开发成本", 1500, "元/㎡规划建面", "前期、配套、勘察设计、不可预见费等", "input"),
    ("营销管理费用率", 0.05, "%", "占销售收入的 5%", "pct"),
    ("增值税及附加率（简化）", 0.05, "%", "占销售收入的综合简化税率，含预征及附加", "pct"),
    ("土地增值税率（简化）", 0.02, "%", "按销售收入 2% 预征口径简化", "pct"),
    ("企业所得税率", 0.25, "%", "利润总额为正时计提", "pct"),
]
r = 17
for name, val, unit, note, kind in rows2:
    ws1.cell(row=r, column=1, value=name).font = F_N
    c = ws1.cell(row=r, column=2, value=val)
    ws1.cell(row=r, column=3, value=unit).font = F_N
    ws1.cell(row=r, column=4, value=note).font = F_NOTE
    if kind == "input":
        c.font = F_IN; c.number_format = FMT_INT
    else:
        c.font = F_IN; c.number_format = FMT_PCT
    for j in range(1, 5):
        ws1.cell(row=r, column=j).border = BORDER
    r += 1

section(ws1, 24, "三、融资与折现参数", 5)
header_row(ws1, 25, ["参数", "数值", "单位", "说明"], 1, FILL_HDR2)
rows3 = [
    ("自有资金比例", 0.40, "%", "占项目总投入（土地+建安+其他开发成本）", "pct"),
    ("开发贷年利率", 0.045, "%", "按月计息，利率÷12", "pct2"),
    ("项目折现率（年）", 0.08, "%", "全投资 NPV 折现率", "pct"),
]
r = 26
for name, val, unit, note, kind in rows3:
    ws1.cell(row=r, column=1, value=name).font = F_N
    c = ws1.cell(row=r, column=2, value=val); c.font = F_IN
    c.number_format = FMT_PCT2 if kind == "pct2" else FMT_PCT
    ws1.cell(row=r, column=3, value=unit).font = F_N
    ws1.cell(row=r, column=4, value=note).font = F_NOTE
    for j in range(1, 5):
        ws1.cell(row=r, column=j).border = BORDER
    r += 1

section(ws1, 30, "四、开发与销售节奏（单位：月，t=0 为拿地当月）", 5)
header_row(ws1, 31, ["参数", "数值", "单位", "说明"], 1, FILL_HDR2)
rows4 = [
    ("开工时点", 1, "月", "拿地后第1个月开工", "int"),
    ("结构封顶时点", 20, "月", "主体结构封顶（现房销售新政下需封顶方可预售）", "int"),
    ("竣工时点", 28, "月", "竣工验收备案", "int"),
    ("销售期", 24, "月", "基准去化周期（24个月）", "int"),
    ("销售启动_封顶后预售", 21, "月", "结构封顶后次月开盘（情景一、三）", "int"),
    ("销售启动_现房销售", 31, "月", "竣工验收后开盘（情景二）", "int"),
    ("回款延迟月数", 3, "月", "预售资金监管/按揭放款滞后（情景三）", "int"),
    ("首付当月回款比例", 0.40, "%", "签约当月到账", "pct"),
    ("按揭次月回款比例", 0.60, "%", "签约次月到账", "pct"),
    ("计算期", 60, "月", "覆盖 0—60 月", "int"),
]
r = 32
for name, val, unit, note, kind in rows4:
    ws1.cell(row=r, column=1, value=name).font = F_N
    c = ws1.cell(row=r, column=2, value=val); c.font = F_IN
    c.number_format = FMT_PCT if kind == "pct" else FMT_INT
    ws1.cell(row=r, column=3, value=unit).font = F_N
    ws1.cell(row=r, column=4, value=note).font = F_NOTE
    for j in range(1, 5):
        ws1.cell(row=r, column=j).border = BORDER
    r += 1

section(ws1, 43, "五、三情景参数（用于 08_敏感性分析）", 5)
header_row(ws1, 44, ["情景", "售价调整", "建安调整", "销售周期(月)"], 1, FILL_HDR2)
for i, (sc, pm, cm, sm) in enumerate([("悲观", -0.10, 0.10, 36), ("基准", 0.0, 0.0, 24), ("乐观", 0.10, -0.05, 18)]):
    rr = 45 + i
    ws1.cell(row=rr, column=1, value=sc).font = F_N
    c2 = ws1.cell(row=rr, column=2, value=pm); c2.font = F_IN; c2.number_format = "+0%;-0%;0%"
    c3 = ws1.cell(row=rr, column=3, value=cm); c3.font = F_IN; c3.number_format = "+0%;-0%;0%"
    c4 = ws1.cell(row=rr, column=4, value=sm); c4.font = F_IN; c4.number_format = "0"
    for j in range(1, 5):
        ws1.cell(row=rr, column=j).border = BORDER

ws1.column_dimensions["A"].width = 24
ws1.column_dimensions["B"].width = 16
ws1.column_dimensions["C"].width = 16
ws1.column_dimensions["D"].width = 56

# ------------------------------------------------------------------ 02
ws2 = wb.create_sheet("02_产品配置")
title(ws2, "A1", "02 产品配置｜户型、面积、套数与售价（基准假设）")
ws2["A2"] = "说明：容积率 1.5 的低密地块，按“洋房+叠拼/大平层”改善定位；均价为整盘加权口径（约 21,970 元/㎡，对应方案设定的 22,000 元/㎡ 基准售价）。"
ws2["A2"].font = F_NOTE
header_row(ws2, 4, ["产品", "户型面积(㎡)", "套数", "产品面积(㎡)", "面积占比", "销售均价(元/㎡)", "销售收入(万元)", "产品定位说明"])
for i, (name, area, units, price, note) in enumerate(PRODUCTS):
    rr = 5 + i
    ws2.cell(row=rr, column=1, value=name).font = F_N
    ws2.cell(row=rr, column=2, value=area).font = F_IN
    ws2.cell(row=rr, column=3, value=units).font = F_IN
    ws2.cell(row=rr, column=4, value=f"=B{rr}*C{rr}").font = F_N
    ws2.cell(row=rr, column=5, value=f"=D{rr}/$D$8").font = F_N
    ws2.cell(row=rr, column=6, value=price).font = F_IN
    ws2.cell(row=rr, column=7, value=f"=D{rr}*F{rr}/10000").font = F_N
    ws2.cell(row=rr, column=8, value=note).font = F_NOTE
    for j in range(1, 9):
        ws2.cell(row=rr, column=j).border = BORDER
    ws2.cell(row=rr, column=2).number_format = FMT_INT
    ws2.cell(row=rr, column=3).number_format = FMT_INT
    ws2.cell(row=rr, column=4).number_format = FMT_INT
    ws2.cell(row=rr, column=5).number_format = FMT_PCT
    ws2.cell(row=rr, column=6).number_format = FMT_INT
    ws2.cell(row=rr, column=7).number_format = FMT_WAN

ws2.cell(row=8, column=1, value="合计").font = F_B
ws2.cell(row=8, column=3, value="=SUM(C5:C7)").font = F_B
ws2.cell(row=8, column=4, value="=SUM(D5:D7)").font = F_B
ws2.cell(row=8, column=5, value="=SUM(E5:E7)").font = F_B
ws2.cell(row=8, column=6, value="=SUMPRODUCT(D5:D7,F5:F7)/D8").font = F_B
ws2.cell(row=8, column=7, value="=SUM(G5:G7)").font = F_B
for j in range(1, 9):
    ws2.cell(row=8, column=j).fill = FILL_SUM
    ws2.cell(row=8, column=j).border = BORDER
ws2.cell(row=8, column=3).number_format = FMT_INT
ws2.cell(row=8, column=4).number_format = FMT_INT
ws2.cell(row=8, column=5).number_format = FMT_PCT
ws2.cell(row=8, column=6).number_format = FMT_INT
ws2.cell(row=8, column=7).number_format = FMT_WAN

ws2["A10"] = "规划建筑面积(㎡)"; ws2["B10"] = "='01_项目参数'!B8"; ws2["B10"].number_format = FMT_INT
ws2["A11"] = "可售面积系数"; ws2["B11"] = "=D8/B10"; ws2["B11"].number_format = FMT_PCT2
ws2["A12"] = "加权平均售价(元/㎡)"; ws2["B12"] = "=F8"; ws2["B12"].number_format = FMT_INT
ws2["A13"] = "地价房价比"; ws2["B13"] = "='01_项目参数'!B12/B12"; ws2["B13"].number_format = FMT_PCT
for rr in range(10, 14):
    ws2.cell(row=rr, column=1).font = F_N
    ws2.cell(row=rr, column=2).font = F_B
    ws2.cell(row=rr, column=1).border = BORDER
    ws2.cell(row=rr, column=2).border = BORDER

ws2.column_dimensions["A"].width = 18
ws2.column_dimensions["B"].width = 13
ws2.column_dimensions["C"].width = 8
ws2.column_dimensions["D"].width = 14
ws2.column_dimensions["E"].width = 10
ws2.column_dimensions["F"].width = 14
ws2.column_dimensions["G"].width = 15
ws2.column_dimensions["H"].width = 46

# ------------------------------------------------------------------ 03
ws3 = wb.create_sheet("03_开发成本")
title(ws3, "A1", "03 开发成本｜土地、建安、其他、营销管理、税费与财务费用")
ws3["A2"] = "说明：金额单位万元；财务费用由 06_现金流量（基准情景）利息合计联动；税费为简化口径（见 01 参数说明）。"
ws3["A2"].font = F_NOTE
header_row(ws3, 4, ["成本项", "计算口径", "金额(万元)", "占销售收入比", "说明"])
costs = [
    ("土地成本", "土地成交总价", "='01_项目参数'!B10", "=C5/$C$15", "2026-10-16 成交价 58,660 万元"),
    ("建安成本", "4,500元/㎡ × 67,140㎡", "='01_项目参数'!B17*'01_项目参数'!B8/10000", "=C6/$C$15", "按规划建筑面积计"),
    ("其他开发成本", "1,500元/㎡ × 67,140㎡", "='01_项目参数'!B18*'01_项目参数'!B8/10000", "=C7/$C$15", "前期、配套、设计、不可预见费"),
    ("营销管理费用", "销售收入 × 5%", "='02_产品配置'!G8*'01_项目参数'!B19", "=C8/$C$15", "含广告推广、销售代理、管理费用"),
    ("增值税及附加", "销售收入 × 5%（简化）", "='02_产品配置'!G8*'01_项目参数'!B20", "=C9/$C$15", "简化按销售收入综合税率"),
    ("土地增值税", "销售收入 × 2%（简化）", "='02_产品配置'!G8*'01_项目参数'!B21", "=C10/$C$15", "按预征口径简化"),
]
for i, (name, basis, formula, share, note) in enumerate(costs):
    rr = 5 + i
    ws3.cell(row=rr, column=1, value=name).font = F_N
    ws3.cell(row=rr, column=2, value=basis).font = F_NOTE
    c = ws3.cell(row=rr, column=3, value=formula); c.font = F_N; c.number_format = FMT_WAN
    cs = ws3.cell(row=rr, column=4, value=share); cs.font = F_N; cs.number_format = FMT_PCT
    ws3.cell(row=rr, column=5, value=note).font = F_NOTE
    for j in range(1, 6):
        ws3.cell(row=rr, column=j).border = BORDER

ws3.cell(row=11, column=1, value="经营成本及税费小计").font = F_B
ws3.cell(row=11, column=3, value="=SUM(C5:C10)").font = F_B
ws3.cell(row=11, column=4, value="=C11/$C$15").font = F_B
ws3.cell(row=12, column=1, value="财务费用（利息）").font = F_N
ws3.cell(row=12, column=2, value="06_现金流量 情景一 利息合计").font = F_NOTE
ws3.cell(row=12, column=3, value="='06_现金流量'!C17").font = F_N
ws3.cell(row=12, column=4, value="=C12/$C$15").font = F_N
ws3.cell(row=13, column=1, value="总成本费用").font = F_B
ws3.cell(row=13, column=3, value="=C11+C12").font = F_B
ws3.cell(row=13, column=4, value="=C13/$C$15").font = F_B
ws3.cell(row=15, column=1, value="销售收入").font = F_N
ws3.cell(row=15, column=3, value="='02_产品配置'!G8").font = F_N
ws3.cell(row=15, column=5, value="引自 02_产品配置").font = F_NOTE
for rr in [11, 12, 13, 15]:
    for j in range(1, 6):
        ws3.cell(row=rr, column=j).border = BORDER
    ws3.cell(row=rr, column=3).number_format = FMT_WAN
    ws3.cell(row=rr, column=4).number_format = FMT_PCT
for rr in [11, 13]:
    for j in range(1, 6):
        ws3.cell(row=rr, column=j).fill = FILL_SUM

ws3.column_dimensions["A"].width = 20
ws3.column_dimensions["B"].width = 26
ws3.column_dimensions["C"].width = 16
ws3.column_dimensions["D"].width = 14
ws3.column_dimensions["E"].width = 40

# ------------------------------------------------------------------ 04
ws4 = wb.create_sheet("04_销售计划")
title(ws4, "A1", "04 销售计划｜24个月去化曲线、月度销售面积与销售收入")
ws4["A2"] = "说明：去化权重为可调输入（蓝字），模型自动归一化为去化率；月度销售面积 = 去化率 × 可售面积；收入 = 面积 × 加权均价。"
ws4["A3"] = "回款：预售口径=签约当月40%+次月60%；现房口径=当月100%。"
ws4["A2"].font = F_NOTE; ws4["A3"].font = F_NOTE

ws4.cell(row=5, column=1, value="销售月份").font = F_B
for k in range(1, 25):
    col = 1 + k  # B..Y
    c = ws4.cell(row=5, column=col, value=k)
    c.font = F_HDR; c.fill = FILL_HDR2; c.alignment = Alignment(horizontal="center"); c.border = BORDER
ws4.cell(row=5, column=1).fill = FILL_HDR2; ws4.cell(row=5, column=1).border = BORDER

# row6 去化权重(输入)
ws4.cell(row=6, column=1, value="去化权重（输入）").font = F_N
for k in range(24):
    c = ws4.cell(row=6, column=2 + k, value=float(W24[k] * 100))
    c.font = F_IN; c.number_format = "0.00"; c.border = BORDER
# row7 去化率
ws4.cell(row=7, column=1, value="月度去化率").font = F_N
for k in range(24):
    col = 2 + k
    L = get_column_letter(col)
    c = ws4.cell(row=7, column=col, value=f"={L}6/SUM($B$6:$Y$6)")
    c.font = F_N; c.number_format = FMT_PCT2; c.border = BORDER
# row8 销售面积
ws4.cell(row=8, column=1, value="月度销售面积(㎡)").font = F_N
for k in range(24):
    col = 2 + k; L = get_column_letter(col)
    c = ws4.cell(row=8, column=col, value=f"={L}7*'02_产品配置'!$D$8")
    c.font = F_N; c.number_format = FMT_INT; c.border = BORDER
# row9 累计销售面积
ws4.cell(row=9, column=1, value="累计销售面积(㎡)").font = F_N
for k in range(24):
    col = 2 + k; L = get_column_letter(col)
    c = ws4.cell(row=9, column=col, value=(f"=B8" if k == 0 else f"={get_column_letter(col-1)}9+{L}8"))
    c.font = F_N; c.number_format = FMT_INT; c.border = BORDER
# row10 销售收入
ws4.cell(row=10, column=1, value="月度销售收入(万元)").font = F_N
for k in range(24):
    col = 2 + k; L = get_column_letter(col)
    c = ws4.cell(row=10, column=col, value=f"={L}8*'02_产品配置'!$F$8/10000")
    c.font = F_N; c.number_format = FMT_WAN; c.border = BORDER
# row11 累计销售收入
ws4.cell(row=11, column=1, value="累计销售收入(万元)").font = F_N
for k in range(24):
    col = 2 + k; L = get_column_letter(col)
    c = ws4.cell(row=11, column=col, value=(f"=B10" if k == 0 else f"={get_column_letter(col-1)}11+{L}10"))
    c.font = F_N; c.number_format = FMT_WAN; c.border = BORDER
# row12 当月回款_预售
ws4.cell(row=12, column=1, value="当月回款_预售(万元)").font = F_N
for k in range(24):
    col = 2 + k; L = get_column_letter(col)
    if k == 0:
        f = f"={L}10*'01_项目参数'!$B$39"
    else:
        f = f"={L}10*'01_项目参数'!$B$39+{get_column_letter(col-1)}10*'01_项目参数'!$B$40"
    c = ws4.cell(row=12, column=col, value=f)
    c.font = F_N; c.number_format = FMT_WAN; c.border = BORDER
# row13 当月回款_现房
ws4.cell(row=13, column=1, value="当月回款_现房(万元)").font = F_N
for k in range(24):
    col = 2 + k; L = get_column_letter(col)
    c = ws4.cell(row=13, column=col, value=f"={L}10")
    c.font = F_N; c.number_format = FMT_WAN; c.border = BORDER
ws4.column_dimensions["A"].width = 24
for k in range(24):
    ws4.column_dimensions[get_column_letter(2 + k)].width = 10

# ------------------------------------------------------------------ 05
ws5 = wb.create_sheet("05_资金计划")
title(ws5, "A1", "05 资金计划｜融资方案与月度成本分摊")
section(ws5, 4, "一、融资总量（基准口径）", 5)
header_row(ws5, 5, ["指标", "数值", "单位", "说明"])
ws5["A6"] = "项目总投入(土地+建安+其他)"; ws5["B6"] = "='03_开发成本'!C5+'03_开发成本'!C6+'03_开发成本'!C7"
ws5["A7"] = "自有资金"; ws5["B7"] = "=B6*'01_项目参数'!B26"
ws5["A8"] = "开发贷额度"; ws5["B8"] = "=B6-B7"
ws5["A9"] = "开发贷年利率"; ws5["B9"] = "='01_项目参数'!B27"
for rr in range(6, 10):
    ws5.cell(row=rr, column=1).font = F_N
    ws5.cell(row=rr, column=2).font = F_B
    ws5.cell(row=rr, column=2).number_format = FMT_PCT2 if rr == 9 else FMT_WAN
    for j in range(1, 5):
        ws5.cell(row=rr, column=j).border = BORDER
ws5["C6"] = "万元"; ws5["C7"] = "万元"; ws5["C8"] = "万元"; ws5["C9"] = "%"
ws5["D6"] = "土地 58,660 + 建安 30,213 + 其他 10,071 = 98,944 万元"
ws5["D7"] = "总投入 × 自有资金比例 40%"
ws5["D8"] = "总投入 − 自有资金（60%）"
ws5["D9"] = "按月计息：年利率 ÷ 12"
for rr in range(6, 10):
    ws5.cell(row=rr, column=3).font = F_N; ws5.cell(row=rr, column=4).font = F_NOTE

section(ws5, 12, "二、月度成本分摊权重（t=0—27 月；建安与其他开发成本按施工 S 曲线分摊）", 5)
ws5.cell(row=13, column=1, value="月份 t").font = F_B
ws5.cell(row=14, column=1, value="分摊权重（输入）").font = F_N
for t in range(0, 28):
    col = 4 + t  # D..AE
    c = ws5.cell(row=13, column=col, value=t)
    c.font = F_N; c.alignment = Alignment(horizontal="center"); c.border = BORDER
    wv = 0.0 if t == 0 else float(W27[t - 1])
    c2 = ws5.cell(row=14, column=col, value=round(wv, 6))
    c2.font = F_IN; c2.number_format = "0.0000"; c2.border = BORDER
ws5.cell(row=15, column=1, value="权重合计").font = F_N
ws5.cell(row=15, column=4, value="=SUM(D14:AE14)").font = F_N
ws5.cell(row=15, column=4).number_format = "0.0000"
ws5.column_dimensions["A"].width = 30
ws5.column_dimensions["B"].width = 14
ws5.column_dimensions["C"].width = 8
ws5.column_dimensions["D"].width = 22

# ------------------------------------------------------------------ 06
ws6 = wb.create_sheet("06_现金流量")
title(ws6, "A1", "06 现金流量｜三种销售制度情景的月度现金流引擎（t=0—60 月，单位：万元）")
ws6["A2"] = ("说明：三种情景的成本与售价假设相同，仅“销售启动时点 / 回款节奏”不同："
             "情景一 封顶后预售（基准，21月开盘、当月40%+次月60%）；情景二 现房销售（31月开盘、当月100%）；"
             "情景三 封顶后预售+回款延迟3个月（预售资金监管/按揭滞后）。融资规则：自有资金40%期初到位，缺口由开发贷补足（上限=总投入60%），"
             "销售回款盈余优先还贷，贷款还清后的盈余即期分配给股东。")
ws6["A2"].font = F_NOTE

COLS = [get_column_letter(4 + t) for t in range(T + 1)]  # D..BL
LAST_COL = COLS[-1]

ROW_LABELS = [
    ("rev", "签约销售收入"),
    ("cash_in", "销售回款"),
    ("land", "土地成本"),
    ("build", "建安成本"),
    ("other", "其他开发成本"),
    ("mkt", "营销管理费用"),
    ("tax", "增值税及附加+土地增值税"),
    ("op", "经营净现金流"),
    ("cum_op", "累计经营净现金流（合计列=最低点）"),
    ("loan_beg", "期初贷款余额"),
    ("interest", "利息费用"),
    ("cash_beg", "期初现金余额"),
    ("equity", "自有资金投入"),
    ("avail", "可用现金（还本付息前）"),
    ("draw", "新增贷款"),
    ("repay", "归还贷款"),
    ("loan_end", "期末贷款余额（合计列=峰值）"),
    ("dist", "股东现金分配"),
    ("topup", "追加资本金（资金缺口补充）"),
    ("cash_end", "期末现金余额"),
    ("eq_cf", "股东净现金流"),
    ("cum_eq", "累计股东净现金流（合计列=最低点）"),
    ("op_at", "税后经营净现金流（辅助：T月扣所得税）"),
    ("eq_at", "税后股东净现金流（辅助：T月扣所得税）"),
]
ROW_OFFSET = {k: i + 2 for i, (k, _) in enumerate(ROW_LABELS)}  # +1 for 月份 row at title+1? see below

SCEN = [
    dict(key="S1", title_row=5, name="情景一｜封顶后预售（基准）：第21月开盘，首付40%当月+按揭60%次月回款", mode="presale",
         start_ref="'01_项目参数'!$B$36"),
    dict(key="S2", title_row=31, name="情景二｜现房销售：第31月（竣工验收后）开盘，签约当月100%回款", mode="cash",
         start_ref="'01_项目参数'!$B$37"),
    dict(key="S3", title_row=57, name="情景三｜封顶后预售＋回款延迟3个月：签约节奏同情景一，回款整体滞后3个月", mode="delay",
         start_ref="'01_项目参数'!$B$36"),
]

# 注意：01_项目参数 中 销售启动_封顶后预售 = B36? 核对：row 32 开工(B32), 33 封顶(B33), 34 竣工(B34), 35 销售期(B35), 36 销售启动_封顶预售, 37 销售启动_现房, 38 回款延迟, 39 首付, 40 按揭, 41 计算期
# 因此上面 start_ref 用 B36 / B37，回款比例 B39 / B40，延迟 B38。

for sc in SCEN:
    tr = sc["title_row"]
    c = ws6.cell(row=tr, column=1, value=sc["name"])
    c.font = Font(name="等线", size=11, bold=True, color="FFFFFF")
    for j in range(1, 6 + T + 1):
        ws6.cell(row=tr, column=j).fill = FILL_HDR
    # 月份行
    r_m = tr + 1
    ws6.cell(row=r_m, column=1, value="月份 t").font = F_B
    ws6.cell(row=r_m, column=3, value="合计/汇总").font = F_B
    for t in range(T + 1):
        cc = ws6.cell(row=r_m, column=4 + t, value=t)
        cc.font = F_N; cc.alignment = Alignment(horizontal="center"); cc.fill = FILL_GREY
    # 行标签
    for i, (k, lab) in enumerate(ROW_LABELS):
        rr = tr + 1 + i + 1  # 月份行之后
        ws6.cell(row=rr, column=1, value=lab).font = F_B if k in ("op", "cum_op", "loan_end", "cum_eq") else F_N
    # 行号映射
    R = {k: tr + 1 + i + 2 for i, (k, _) in enumerate(ROW_LABELS)}  # month row is tr+2? fix below
    # 重新计算：title=tr; 月份行=tr+1 ... 这里 R 直接给出
    R = {k: tr + 2 + i for i, (k, _) in enumerate(ROW_LABELS)}  # month row at tr+2? we placed at tr+1 -> see note
    # 修正：上面已把月份行放在 tr+1，故数据行从 tr+2 开始
    # 重新写入标签以对齐
    for i, (k, lab) in enumerate(ROW_LABELS):
        rr = tr + 2 + i
        ws6.cell(row=rr, column=1, value=lab).font = F_B if k in ("op", "cum_op", "loan_end", "cum_eq") else F_N
        ws6.cell(row=rr, column=1).border = BORDER

    # 各月公式
    for t in range(T + 1):
        col = 4 + t
        L = get_column_letter(col)
        W = get_column_letter(col - 1) if t > 0 else None

        def F(k, tt=t, LL=L, WW=W):
            return f"{LL}{R[k]}"

        # month
        # rev
        if sc["mode"] == "cash":
            f_rev = (f"=IF(AND({t}>={sc['start_ref']},{t}<={sc['start_ref']}+'01_项目参数'!$B$35-1),"
                     f"INDEX('04_销售计划'!$B$10:$Y$10,1,{t}-{sc['start_ref']}+1),0)")
        else:
            f_rev = (f"=IF(AND({t}>={sc['start_ref']},{t}<={sc['start_ref']}+'01_项目参数'!$B$35-1),"
                     f"INDEX('04_销售计划'!$B$10:$Y$10,1,{t}-{sc['start_ref']}+1),0)")
        ws6.cell(row=R["rev"], column=col, value=f_rev)

        # cash_in
        if sc["mode"] == "presale":
            if t == 0:
                f_ci = f"='01_项目参数'!$B$39*{L}{R['rev']}"
            else:
                f_ci = f"='01_项目参数'!$B$39*{L}{R['rev']}+'01_项目参数'!$B$40*{W}{R['rev']}"
        elif sc["mode"] == "cash":
            f_ci = f"=('01_项目参数'!$B$39+'01_项目参数'!$B$40)*{L}{R['rev']}"
        else:  # delay
            parts = []
            if t >= 3:
                parts.append(f"'01_项目参数'!$B$39*{get_column_letter(col-3)}{R['rev']}")
            if t >= 4:
                parts.append(f"'01_项目参数'!$B$40*{get_column_letter(col-4)}{R['rev']}")
            f_ci = "=" + ("+".join(parts) if parts else "0")
        ws6.cell(row=R["cash_in"], column=col, value=f_ci)

        # land
        if t == 0:
            ws6.cell(row=R["land"], column=col, value="='01_项目参数'!$B$10")
        else:
            ws6.cell(row=R["land"], column=col, value=0)
        # build / other via weights in 05 (D14..AE14 for t=0..27)
        if 1 <= t <= 27:
            wcell = f"'05_资金计划'!${get_column_letter(4 + t)}$14"
            ws6.cell(row=R["build"], column=col, value=f"='03_开发成本'!$C$6*{wcell}")
            ws6.cell(row=R["other"], column=col, value=f"='03_开发成本'!$C$7*{wcell}")
        else:
            ws6.cell(row=R["build"], column=col, value=0)
            ws6.cell(row=R["other"], column=col, value=0)
        # mkt & tax
        ws6.cell(row=R["mkt"], column=col, value=f"={L}{R['rev']}*'01_项目参数'!$B$19")
        ws6.cell(row=R["tax"], column=col, value=f"={L}{R['rev']}*('01_项目参数'!$B$20+'01_项目参数'!$B$21)")
        # op
        ws6.cell(row=R["op"], column=col,
                 value=f"={L}{R['cash_in']}-{L}{R['land']}-{L}{R['build']}-{L}{R['other']}-{L}{R['mkt']}-{L}{R['tax']}")
        # cum op
        ws6.cell(row=R["cum_op"], column=col, value=(f"={L}{R['op']}" if t == 0 else f"={W}{R['cum_op']}+{L}{R['op']}"))
        # loan beg
        ws6.cell(row=R["loan_beg"], column=col, value=(0 if t == 0 else f"={W}{R['loan_end']}"))
        # interest
        ws6.cell(row=R["interest"], column=col, value=f"={L}{R['loan_beg']}*'01_项目参数'!$B$27/12")
        # cash beg
        ws6.cell(row=R["cash_beg"], column=col, value=(0 if t == 0 else f"={W}{R['cash_end']}"))
        # equity
        ws6.cell(row=R["equity"], column=col, value=("='05_资金计划'!$B$7" if t == 0 else 0))
        # avail
        ws6.cell(row=R["avail"], column=col,
                 value=f"={L}{R['cash_beg']}+{L}{R['equity']}+{L}{R['op']}-{L}{R['interest']}")
        # draw
        ws6.cell(row=R["draw"], column=col,
                 value=f"=IF({L}{R['avail']}<0,MIN(-{L}{R['avail']},'05_资金计划'!$B$8-{L}{R['loan_beg']}),0)")
        # repay
        ws6.cell(row=R["repay"], column=col, value=f"=IF({L}{R['avail']}>0,MIN({L}{R['avail']},{L}{R['loan_beg']}),0)")
        # loan end
        ws6.cell(row=R["loan_end"], column=col, value=f"={L}{R['loan_beg']}+{L}{R['draw']}-{L}{R['repay']}")
        # dist
        ws6.cell(row=R["dist"], column=col,
                 value=f"=IF(AND({L}{R['avail']}>0,{L}{R['loan_end']}=0),{L}{R['avail']}-{L}{R['repay']},0)")
        # topup：可用现金 + 新增贷款 − 还款 仍为负 → 追加资本金补足（避免期末现金为负＝无成本透支）
        ws6.cell(row=R["topup"], column=col,
                 value=f"=MAX(0,-({L}{R['avail']}+{L}{R['draw']}-{L}{R['repay']}))")
        # cash end
        ws6.cell(row=R["cash_end"], column=col,
                 value=f"={L}{R['avail']}+{L}{R['draw']}+{L}{R['topup']}-{L}{R['repay']}-{L}{R['dist']}")
        # eq cf
        ws6.cell(row=R["eq_cf"], column=col, value=f"={L}{R['dist']}-{L}{R['equity']}-{L}{R['topup']}")
        # cum eq
        ws6.cell(row=R["cum_eq"], column=col, value=(f"={L}{R['eq_cf']}" if t == 0 else f"={W}{R['cum_eq']}+{L}{R['eq_cf']}"))
        # 税后辅助行（计算期末一次性扣除企业所得税）
        if t == T:
            tax_formula = f"MAX(0,$C${R['op']}-$C${R['interest']})*'01_项目参数'!$B$22"
            ws6.cell(row=R["op_at"], column=col, value=f"={L}{R['op']}-{tax_formula}")
            ws6.cell(row=R["eq_at"], column=col, value=f"={L}{R['eq_cf']}-{tax_formula}")
        else:
            ws6.cell(row=R["op_at"], column=col, value=f"={L}{R['op']}")
            ws6.cell(row=R["eq_at"], column=col, value=f"={L}{R['eq_cf']}")

    # 合计/汇总列 C
    for k, _ in ROW_LABELS:
        rr = R[k]
        if k in ("cum_op", "cum_eq"):
            ws6.cell(row=rr, column=3, value=f"=MIN(D{rr}:{LAST_COL}{rr})")
        elif k in ("loan_end", "cash_end"):
            ws6.cell(row=rr, column=3, value=f"=MAX(D{rr}:{LAST_COL}{rr})")
        elif k in ("loan_beg", "cash_beg"):
            ws6.cell(row=rr, column=3, value="")
        else:
            ws6.cell(row=rr, column=3, value=f"=SUM(D{rr}:{LAST_COL}{rr})")
        ws6.cell(row=rr, column=3).number_format = FMT_WAN
        ws6.cell(row=rr, column=3).font = F_B
    for k in ("op", "cum_op", "loan_end", "cum_eq"):
        rr = R[k]
        for j in range(1, 6 + T + 1):
            ws6.cell(row=rr, column=j).fill = FILL_SUM

    # 记录关键行号
    sc["R"] = R

# 格式化 06 数值
for sc in SCEN:
    for k, rr in sc["R"].items():
        if k == "month":
            continue
        for col in range(4, 5 + T + 1):
            ws6.cell(row=rr, column=col).number_format = FMT_WAN

ws6.column_dimensions["A"].width = 28
ws6.column_dimensions["B"].width = 3
ws6.column_dimensions["C"].width = 13
for t in range(T + 1):
    ws6.column_dimensions[get_column_letter(4 + t)].width = 9.5
ws6.freeze_panes = "D6"

R1 = SCEN[0]["R"]  # 基准情景行号

# ------------------------------------------------------------------ 07
ws7 = wb.create_sheet("07_投资收益")
title(ws7, "A1", "07 投资收益｜利润表、IRR、NPV、投资回收期与保本售价（基准情景）")
ws7["A2"] = "说明：除特别注明外，指标均联动 06_现金流量 情景一（封顶后预售）与 03_开发成本；IRR 为月度现金流 IRR 年化（(1+月IRR)^12−1）。"
ws7["A2"].font = F_NOTE
header_row(ws7, 4, ["指标", "数值", "单位", "计算说明"])
inv = [
    ("销售收入", f"='06_现金流量'!C{R1['rev']}", "万元", "签约销售收入合计", FMT_WAN, "f"),
    ("土地成本", f"='06_现金流量'!C{R1['land']}", "万元", "成交总价 58,660 万元", FMT_WAN, "f"),
    ("建安成本", f"='06_现金流量'!C{R1['build']}", "万元", "4,500元/㎡ × 67,140㎡", FMT_WAN, "f"),
    ("其他开发成本", f"='06_现金流量'!C{R1['other']}", "万元", "1,500元/㎡ × 67,140㎡", FMT_WAN, "f"),
    ("营销管理费用", f"='06_现金流量'!C{R1['mkt']}", "万元", "销售收入 × 5%", FMT_WAN, "f"),
    ("增值税及附加+土地增值税", f"='06_现金流量'!C{R1['tax']}", "万元", "销售收入 × 7%（简化）", FMT_WAN, "f"),
]
r = 5
for name, formula, unit, note, fmt, kind in inv:
    ws7.cell(row=r, column=1, value=name).font = F_N
    c = ws7.cell(row=r, column=2, value=formula); c.font = F_N; c.number_format = fmt
    ws7.cell(row=r, column=3, value=unit).font = F_N
    ws7.cell(row=r, column=4, value=note).font = F_NOTE
    r += 1

ws7.cell(row=11, column=1, value="经营成本及税费小计").font = F_B
ws7.cell(row=11, column=2, value="=SUM(B6:B10)").font = F_B
ws7.cell(row=11, column=2).number_format = FMT_WAN
ws7.cell(row=11, column=3, value="万元").font = F_N
ws7.cell(row=11, column=4, value="土地+建安+其他+营销管理+税费").font = F_NOTE

ws7.cell(row=12, column=1, value="财务费用（利息）").font = F_N
ws7.cell(row=12, column=2, value=f"='06_现金流量'!C{R1['interest']}").font = F_N
ws7.cell(row=12, column=2).number_format = FMT_WAN
ws7.cell(row=12, column=3, value="万元").font = F_N
ws7.cell(row=12, column=4, value="开发贷按月计息（06 情景一 利息合计）").font = F_NOTE

ws7.cell(row=13, column=1, value="总成本费用").font = F_B
ws7.cell(row=13, column=2, value="=B11+B12").font = F_B
ws7.cell(row=13, column=2).number_format = FMT_WAN
ws7.cell(row=13, column=3, value="万元").font = F_N
ws7.cell(row=13, column=4, value="经营成本及税费+财务费用").font = F_NOTE

ws7.cell(row=14, column=1, value="税前利润").font = F_B
ws7.cell(row=14, column=2, value="=B5-B13").font = F_B
ws7.cell(row=14, column=2).number_format = FMT_WAN
ws7.cell(row=14, column=3, value="万元").font = F_N
ws7.cell(row=14, column=4, value="销售收入−总成本费用").font = F_NOTE

ws7.cell(row=15, column=1, value="企业所得税").font = F_N
ws7.cell(row=15, column=2, value="=MAX(0,B14)*'01_项目参数'!B22").font = F_N
ws7.cell(row=15, column=2).number_format = FMT_WAN
ws7.cell(row=15, column=3, value="万元").font = F_N
ws7.cell(row=15, column=4, value="税前利润×25%（亏损不计提）").font = F_NOTE

ws7.cell(row=16, column=1, value="净利润").font = F_B
ws7.cell(row=16, column=2, value="=B14-B15").font = F_B
ws7.cell(row=16, column=2).number_format = FMT_WAN
ws7.cell(row=16, column=3, value="万元").font = F_N
ws7.cell(row=16, column=4, value="税前利润−所得税").font = F_NOTE

ws7.cell(row=17, column=1, value="销售净利率").font = F_B
ws7.cell(row=17, column=2, value="=B16/B5").font = F_B
ws7.cell(row=17, column=2).number_format = FMT_PCT
ws7.cell(row=17, column=3, value="%").font = F_N
ws7.cell(row=17, column=4, value="净利润÷销售收入（行业通常要求 ≥10%）").font = F_NOTE

ws7.cell(row=18, column=1, value="成本利润率").font = F_N
ws7.cell(row=18, column=2, value="=B16/B13").font = F_N
ws7.cell(row=18, column=2).number_format = FMT_PCT
ws7.cell(row=18, column=3, value="%").font = F_N
ws7.cell(row=18, column=4, value="净利润÷总成本费用").font = F_NOTE

ws7.cell(row=19, column=1, value="地价房价比").font = F_N
ws7.cell(row=19, column=2, value="='02_产品配置'!B13").font = F_N
ws7.cell(row=19, column=2).number_format = FMT_PCT
ws7.cell(row=19, column=3, value="%").font = F_N
ws7.cell(row=19, column=4, value="成交楼面价÷加权平均售价（8,737÷21,970）").font = F_NOTE

ws7.cell(row=20, column=1, value="全投资IRR（年化，税后）").font = F_B
ws7.cell(row=20, column=2, value=f"=(1+IRR('06_现金流量'!D{R1['op_at']}:{LAST_COL}{R1['op_at']},0.01))^12-1").font = F_B
ws7.cell(row=20, column=2).number_format = FMT_PCT
ws7.cell(row=20, column=3, value="%").font = F_N
ws7.cell(row=20, column=4, value="不含融资的税后经营净现金流 IRR（所得税期末清缴，简化）").font = F_NOTE

ws7.cell(row=21, column=1, value="资本金IRR（年化，税后）").font = F_B
ws7.cell(row=21, column=2, value=f"=(1+IRR('06_现金流量'!D{R1['eq_at']}:{LAST_COL}{R1['eq_at']},0.01))^12-1").font = F_B
ws7.cell(row=21, column=2).number_format = FMT_PCT
ws7.cell(row=21, column=3, value="%").font = F_N
ws7.cell(row=21, column=4, value="股东净现金流 IRR（−自有资金投入＋股东分配，税后）").font = F_NOTE

ws7.cell(row=22, column=1, value="全投资NPV（税后，万元）").font = F_B
ws7.cell(row=22, column=2, value=f"='06_现金流量'!D{R1['op_at']}+NPV((1+'01_项目参数'!B28)^(1/12)-1,'06_现金流量'!E{R1['op_at']}:{LAST_COL}{R1['op_at']})").font = F_B
ws7.cell(row=22, column=2).number_format = FMT_WAN
ws7.cell(row=22, column=3, value="万元").font = F_N
ws7.cell(row=22, column=4, value="按月折现（折现率 8%/年，税后口径）").font = F_NOTE

ws7.cell(row=23, column=1, value="静态投资回收期（税后）").font = F_N
ws7.cell(row=23, column=2, value="=B39").font = F_N
ws7.cell(row=23, column=2).number_format = "0"
ws7.cell(row=23, column=3, value="月").font = F_N
ws7.cell(row=23, column=4, value="税后累计经营净现金流由负转正的月份（见下方辅助行 38—39）").font = F_NOTE

ws7.cell(row=24, column=1, value="峰值资金需求").font = F_B
ws7.cell(row=24, column=2, value=f"=-'06_现金流量'!C{R1['cum_op']}").font = F_B
ws7.cell(row=24, column=2).number_format = FMT_WAN
ws7.cell(row=24, column=3, value="万元").font = F_N
ws7.cell(row=24, column=4, value="累计经营净现金流最低点的绝对值（全投资口径）").font = F_NOTE

ws7.cell(row=25, column=1, value="峰值贷款余额").font = F_N
ws7.cell(row=25, column=2, value=f"='06_现金流量'!C{R1['loan_end']}").font = F_N
ws7.cell(row=25, column=2).number_format = FMT_WAN
ws7.cell(row=25, column=3, value="万元").font = F_N
ws7.cell(row=25, column=4, value="开发贷额度使用上限（额度 59,366 万元）").font = F_NOTE

ws7.cell(row=26, column=1, value="保本销售均价（税前利润=0）").font = F_N
ws7.cell(row=26, column=2, value="=((B6+B7+B8+B12)/(1-'01_项目参数'!B19-'01_项目参数'!B20-'01_项目参数'!B21))*10000/'02_产品配置'!D8").font = F_N
ws7.cell(row=26, column=2).number_format = FMT_INT
ws7.cell(row=26, column=3, value="元/㎡").font = F_N
ws7.cell(row=26, column=4, value="覆盖土地、建安、其他、财务费用及税费的盈亏平衡售价").font = F_NOTE

ws7.cell(row=27, column=1, value="实现10%净利率所需售价").font = F_N
ws7.cell(row=27, column=2, value="=((B6+B7+B8+B12)/(1-'01_项目参数'!B19-'01_项目参数'!B20-'01_项目参数'!B21-0.10/(1-'01_项目参数'!B22)))*10000/'02_产品配置'!D8").font = F_N
ws7.cell(row=27, column=2).number_format = FMT_INT
ws7.cell(row=27, column=3, value="元/㎡").font = F_N
ws7.cell(row=27, column=4, value="净利率=10% 所需加权平均售价（安全边际指标）").font = F_NOTE

for rr in range(5, 28):
    for j in range(1, 5):
        ws7.cell(row=rr, column=j).border = BORDER
for rr in [11, 13, 14, 16, 17, 24]:
    for j in range(1, 5):
        ws7.cell(row=rr, column=j).fill = FILL_SUM

# 折现累计行（动态回收期）：放在 07 下方辅助区
ws7.cell(row=30, column=1, value="辅助：基准情景累计折现经营净现金流（动态投资回收期）").font = F_SEC
ws7.cell(row=31, column=1, value="月份 t").font = F_B
for t in range(T + 1):
    ws7.cell(row=31, column=4 + t, value=t).font = F_N
ws7.cell(row=32, column=1, value="折现净现金流").font = F_N
ws7.cell(row=33, column=1, value="累计折现净现金流").font = F_N
for t in range(T + 1):
    col = 4 + t; L = get_column_letter(col)
    if t == 0:
        ws7.cell(row=32, column=col, value=f"='06_现金流量'!D{R1['op']}")
        ws7.cell(row=33, column=col, value=f"={L}32")
    else:
        ws7.cell(row=32, column=col, value=f"='06_现金流量'!{L}{R1['op']}/(1+(1+'01_项目参数'!B28)^(1/12)-1)^{t}")
        ws7.cell(row=33, column=col, value=f"={get_column_letter(col-1)}33+{L}32")
ws7.cell(row=35, column=1, value="动态投资回收期").font = F_B
ws7.cell(row=35, column=2, value=f"=COUNTIF(D33:{LAST_COL}33,\"<0\")").font = F_B
ws7.cell(row=35, column=3, value="月").font = F_N
ws7.cell(row=36, column=1, value="净现值NPV（税前参考，未扣所得税）").font = F_N
ws7.cell(row=36, column=2, value=f"={LAST_COL}33").font = F_N
ws7.cell(row=36, column=2).number_format = FMT_WAN
ws7.cell(row=36, column=3, value="万元").font = F_N
ws7.cell(row=36, column=4, value="辅助校验：税前经营净现金流折现累计；与 B22 税后口径（2,835 万元）不同，不可直接比较").font = F_NOTE
for rr in [35, 36]:
    ws7.cell(row=rr, column=2).number_format = "0" if rr == 35 else FMT_WAN

# 基准情景追加资本金（正常应为 0；若>0 说明基准情景也需要股东追加投入）
ws7.cell(row=28, column=1, value="基准情景追加资本金（万元）").font = F_N
ws7.cell(row=28, column=2, value=f"='06_现金流量'!C{R1['topup']}").font = F_N
ws7.cell(row=28, column=2).number_format = FMT_WAN
ws7.cell(row=28, column=3, value="万元").font = F_N
ws7.cell(row=28, column=4, value="开发贷额度用尽后的资金缺口，由股东追加投入补足（06 表『追加资本金』行合计）").font = F_NOTE
for j in range(1, 5):
    ws7.cell(row=28, column=j).border = BORDER

# 税后累计经营净现金流（辅助，静态回收期税后口径）
ws7.cell(row=38, column=1, value="辅助：税后累计经营净现金流").font = F_N
for t in range(T + 1):
    col = 4 + t; L = get_column_letter(col)
    if t < T:
        ws7.cell(row=38, column=col, value=f"='06_现金流量'!{L}{R1['cum_op']}")
    else:
        ws7.cell(row=38, column=col, value=f"='06_现金流量'!{L}{R1['cum_op']}-$B$15")
    ws7.cell(row=38, column=col).number_format = FMT_WAN
ws7.cell(row=39, column=1, value="税后静态投资回收期（月）").font = F_N
ws7.cell(row=39, column=2, value=f"=COUNTIF(D38:{LAST_COL}38,\"<0\")").font = F_B
ws7.cell(row=39, column=2).number_format = "0"

ws7.column_dimensions["A"].width = 28
ws7.column_dimensions["B"].width = 18
ws7.column_dimensions["C"].width = 10
ws7.column_dimensions["D"].width = 52

# ------------------------------------------------------------------ 08
ws8 = wb.create_sheet("08_敏感性分析")
title(ws8, "A1", "08 敏感性分析｜售价×建安成本 净利率矩阵 · 三情景 · 销售制度情景")
ws8["A2"] = "说明：① 二维矩阵为公式联动（净利率，含所得税，财务费用取基准情景利息合计）；② 三情景与销售制度情景由月度现金流引擎测算，可直接比较。"
ws8["A2"].font = F_NOTE

# Part 1 二维矩阵
ws8.cell(row=4, column=1, value="一、净利率敏感性矩阵（行：建安成本 元/㎡；列：销售均价 元/㎡）").font = F_SEC
prices = [18000, 20000, 22000, 24000, 26000]
costs = [3500, 4000, 4500, 5000, 5500]
ws8.cell(row=6, column=1, value="建安成本＼销售均价").font = F_B
ws8.cell(row=6, column=1).fill = FILL_HDR2; ws8.cell(row=6, column=1).font = F_HDR
for j, p in enumerate(prices):
    c = ws8.cell(row=6, column=2 + j, value=p)
    c.font = F_HDR; c.fill = FILL_HDR2; c.number_format = FMT_INT
    c.alignment = Alignment(horizontal="center")
for i, bc in enumerate(costs):
    rr = 7 + i
    c = ws8.cell(row=rr, column=1, value=bc)
    c.font = F_HDR; c.fill = FILL_HDR2; c.number_format = FMT_INT
    for j in range(len(prices)):
        col = 2 + j
        L = get_column_letter(col)
        f = (f"=('02_产品配置'!$D$8*{L}$6/10000*(1-'01_项目参数'!$B$19-'01_项目参数'!$B$20-'01_项目参数'!$B$21)"
             f"-'01_项目参数'!$B$10-$A{rr}*'01_项目参数'!$B$8/10000-'03_开发成本'!$C$7-$B$12)"
             f"* (1-'01_项目参数'!$B$22) / ('02_产品配置'!$D$8*{L}$6/10000)")
        # 财务费用固定引用辅助单元格 $B$27（下方写入）
        cc = ws8.cell(row=rr, column=col, value=f)
        cc.number_format = FMT_PCT; cc.font = F_N; cc.border = BORDER
# 辅助：财务费用基准（放在矩阵下方第12行，避免与其他表冲突）
ws8.cell(row=12, column=1, value="基准财务费用(万元，辅助)").font = F_NOTE
ws8.cell(row=12, column=2, value="='03_开发成本'!C12").font = F_NOTE
ws8.cell(row=12, column=2).number_format = FMT_WAN
ws8.cell(row=13, column=1, value="条件格式：红=低净利率（风险），绿=高净利率；净利率含企业所得税，财务费用取基准情景利息合计。").font = F_NOTE

ws8.conditional_formatting.add(
    "B7:F11",
    ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84",
                   end_type="max", end_color="63BE7B"))

# Part 2 三情景（Python 引擎测算值）
eng_pess = run_engine(price_mult=0.90, cost_mult=1.10, sales_months=36)
eng_base = run_engine()
eng_opt = run_engine(price_mult=1.10, cost_mult=0.95, sales_months=18)

ws8.cell(row=14, column=1, value="二、三情景对比（售价、建安、销售周期同向变动；由月度现金流引擎测算）").font = F_SEC
header_row(ws8, 15, ["情景", "售价调整", "建安调整", "销售周期(月)", "销售收入(万元)", "总成本费用(万元)",
                     "净利润(万元)", "净利率", "全投资IRR", "资本金IRR", "峰值资金需求(万元)"])
scen_rows = [("悲观", -10, 10, 36, eng_pess), ("基准", 0, 0, 24, eng_base), ("乐观", 10, -5, 18, eng_opt)]
for i, (name, pm, cm, sm, e) in enumerate(scen_rows):
    rr = 16 + i
    ws8.cell(row=rr, column=1, value=name).font = F_B if name == "基准" else F_N
    ws8.cell(row=rr, column=2, value=f"{pm:+d}%").font = F_N
    ws8.cell(row=rr, column=3, value=f"{cm:+d}%").font = F_N
    ws8.cell(row=rr, column=4, value=sm).font = F_N
    ws8.cell(row=rr, column=5, value=round(e["收入"], 2)).font = F_N
    ws8.cell(row=rr, column=6, value=round(e["收入"] - e["净利润"] - e["所得税"], 2)).font = F_N
    ws8.cell(row=rr, column=7, value=round(e["净利润"], 2)).font = F_N
    ws8.cell(row=rr, column=8, value=round(e["净利率"], 4)).font = F_N
    ws8.cell(row=rr, column=9, value=round(e["全投资IRR"], 4)).font = F_N
    ws8.cell(row=rr, column=10, value=round(e["资本金IRR"], 4)).font = F_N
    ws8.cell(row=rr, column=11, value=round(e["峰值资金需求"], 2)).font = F_N
    for j in [5, 6, 7, 11]:
        ws8.cell(row=rr, column=j).number_format = FMT_WAN
    for j in [8, 9, 10]:
        ws8.cell(row=rr, column=j).number_format = FMT_PCT
    for j in range(1, 12):
        ws8.cell(row=rr, column=j).border = BORDER
        if name == "基准":
            ws8.cell(row=rr, column=j).fill = FILL_SUM

# Part 3 销售制度情景（公式联动 06）
ws8.cell(row=21, column=1, value="三、销售制度情景对比（封顶后预售 / 现房销售 / 回款延迟3个月；公式联动 06_现金流量）").font = F_SEC
header_row(ws8, 22, ["指标", "封顶后预售（基准）", "现房销售", "回款延迟3个月", "说明"])
R2, R3 = SCEN[1]["R"], SCEN[2]["R"]
items3 = [
    ("销售回款合计(万元)", f"='06_现金流量'!C{R1['cash_in']}", f"='06_现金流量'!C{R2['cash_in']}", f"='06_现金流量'!C{R3['cash_in']}", FMT_WAN),
    ("财务费用（利息）(万元)", f"='06_现金流量'!C{R1['interest']}", f"='06_现金流量'!C{R2['interest']}", f"='06_现金流量'!C{R3['interest']}", FMT_WAN),
    ("峰值贷款余额(万元)", f"='06_现金流量'!C{R1['loan_end']}", f"='06_现金流量'!C{R2['loan_end']}", f"='06_现金流量'!C{R3['loan_end']}", FMT_WAN),
    ("峰值资金需求(万元)", f"=-'06_现金流量'!C{R1['cum_op']}", f"=-'06_现金流量'!C{R2['cum_op']}", f"=-'06_现金流量'!C{R3['cum_op']}", FMT_WAN),
    ("追加资本金(万元)", f"='06_现金流量'!C{R1['topup']}", f"='06_现金流量'!C{R2['topup']}", f"='06_现金流量'!C{R3['topup']}", FMT_WAN),
    ("静态投资回收期(月)", f"=COUNTIF('06_现金流量'!D{R1['cum_op']}:{LAST_COL}{R1['cum_op']},\"<0\")",
     f"=COUNTIF('06_现金流量'!D{R2['cum_op']}:{LAST_COL}{R2['cum_op']},\"<0\")",
     f"=COUNTIF('06_现金流量'!D{R3['cum_op']}:{LAST_COL}{R3['cum_op']},\"<0\")", "0"),
    ("全投资IRR（年化，税后）", f"=(1+IRR('06_现金流量'!D{R1['op_at']}:{LAST_COL}{R1['op_at']},0.01))^12-1",
     f"=(1+IRR('06_现金流量'!D{R2['op_at']}:{LAST_COL}{R2['op_at']},0.01))^12-1",
     f"=(1+IRR('06_现金流量'!D{R3['op_at']}:{LAST_COL}{R3['op_at']},0.01))^12-1", FMT_PCT),
    ("资本金IRR（年化，税后，含追加资本金）", f"=(1+IRR('06_现金流量'!D{R1['eq_at']}:{LAST_COL}{R1['eq_at']},0.01))^12-1",
     f"=(1+IRR('06_现金流量'!D{R2['eq_at']}:{LAST_COL}{R2['eq_at']},0.01))^12-1",
     f"=(1+IRR('06_现金流量'!D{R3['eq_at']}:{LAST_COL}{R3['eq_at']},0.01))^12-1", FMT_PCT),
]
for i, (name, f1, f2, f3, fmt) in enumerate(items3):
    rr = 23 + i          # 23..30
    ws8.cell(row=rr, column=1, value=name).font = F_N
    for j, f in enumerate([f1, f2, f3]):
        c = ws8.cell(row=rr, column=2 + j, value=f); c.number_format = fmt; c.font = F_N; c.border = BORDER
    ws8.cell(row=rr, column=5, value="").font = F_NOTE

# 净利润/净利率 三制度情景（行号：31 税前利润 / 32 所得税 / 33 净利润 / 34 净利率 / 35 相对基准）
rr = 31
ws8.cell(row=rr, column=1, value="税前利润(万元)").font = F_N
ws8.cell(row=rr, column=2, value=f"='06_现金流量'!C{R1['op']}-'06_现金流量'!C{R1['interest']}").number_format = FMT_WAN
ws8.cell(row=rr, column=3, value=f"='06_现金流量'!C{R2['op']}-'06_现金流量'!C{R2['interest']}").number_format = FMT_WAN
ws8.cell(row=rr, column=4, value=f"='06_现金流量'!C{R3['op']}-'06_现金流量'!C{R3['interest']}").number_format = FMT_WAN
rr = 32
ws8.cell(row=rr, column=1, value="所得税(万元)").font = F_N
for j, colL in zip([2, 3, 4], ["B", "C", "D"]):
    ws8.cell(row=rr, column=j, value=f"=MAX(0,{colL}31)*'01_项目参数'!$B$22").number_format = FMT_WAN
rr = 33
ws8.cell(row=rr, column=1, value="净利润(万元)").font = F_B
for j, colL in zip([2, 3, 4], ["B", "C", "D"]):
    ws8.cell(row=rr, column=j, value=f"={colL}31-{colL}32").number_format = FMT_WAN
    ws8.cell(row=rr, column=j).font = F_B
    ws8.cell(row=rr, column=j).fill = FILL_SUM
rr = 34
ws8.cell(row=rr, column=1, value="销售净利率").font = F_B
for j, colL in zip([2, 3, 4], ["B", "C", "D"]):
    ws8.cell(row=rr, column=j, value=f"={colL}33/'06_现金流量'!C{R1['rev']}").number_format = FMT_PCT
    ws8.cell(row=rr, column=j).font = F_B
rr = 35
ws8.cell(row=rr, column=1, value="相对基准净利率变动").font = F_N
ws8.cell(row=rr, column=2, value="—").font = F_N
ws8.cell(row=rr, column=3, value="=C34-$B$34").number_format = "+0.0%;-0.0%;0.0%"
ws8.cell(row=rr, column=4, value="=D34-$B$34").number_format = "+0.0%;-0.0%;0.0%"
for rrr in range(23, 36):
    for j in range(1, 6):
        ws8.cell(row=rrr, column=j).border = BORDER
        if not ws8.cell(row=rrr, column=j).font.bold:
            ws8.cell(row=rrr, column=j).font = F_N if ws8.cell(row=rrr, column=j).font.color is None or ws8.cell(row=rrr, column=j).font.color.rgb != "FF0000" else ws8.cell(row=rrr, column=j).font

ws8.column_dimensions["A"].width = 26
for j in range(2, 12):
    ws8.column_dimensions[get_column_letter(j)].width = 16

# ------------------------------------------------------------------ 09
ws9 = wb.create_sheet("09_决策看板")
title(ws9, "A1", "09 决策看板｜武汉光谷中心城 P(2026)091 号地块投资测算核心结论")
ws9["A2"] = "本看板核心指标随 01—08 各表参数自动更新；第五部分「结论要点」为基准参数下的文字快照，改参数后请以 07/08 表数字为准。"
ws9["A2"].font = F_NOTE

section(ws9, 4, "一、地块与定位", 6)
ws9["A5"] = "地块"; ws9["B5"] = "='01_项目参数'!B6"
ws9["A6"] = "楼面价（元/㎡）"; ws9["B6"] = "='01_项目参数'!B12"; ws9["B6"].number_format = "#,##0"
ws9["A7"] = "溢价率"; ws9["B7"] = "='01_项目参数'!B13"; ws9["B7"].number_format = FMT_PCT2
ws9["A8"] = "容积率"; ws9["B8"] = "='01_项目参数'!B9"; ws9["B8"].number_format = "0.00"
ws9["A9"] = "可售面积（㎡）"; ws9["B9"] = "='02_产品配置'!D8"; ws9["B9"].number_format = FMT_INT
ws9["A10"] = "加权平均售价（元/㎡）"; ws9["B10"] = "='02_产品配置'!F8"; ws9["B10"].number_format = FMT_INT

section(ws9, 12, "二、核心投资指标（基准情景：封顶后预售、售价≈22,000元/㎡）", 6)
ws9["A13"] = "指标"; ws9["B13"] = "数值"; ws9["C13"] = "参考阈值 / 判读"
kpi = [
    ("销售收入（万元）", "='07_投资收益'!B5", FMT_WAN, "—"),
    ("净利润（万元）", "='07_投资收益'!B16", FMT_WAN, "—"),
    ("销售净利率", "='07_投资收益'!B17", FMT_PCT, "行业通常要求 ≥10%"),
    ("全投资IRR（年化）", "='07_投资收益'!B20", FMT_PCT, "基准收益率 ≥8%"),
    ("资本金IRR（年化）", "='07_投资收益'!B21", FMT_PCT, "—"),
    ("全投资NPV（万元）", "='07_投资收益'!B22", FMT_WAN, ">0 则满足8%折现要求"),
    ("峰值资金需求（万元）", "='07_投资收益'!B24", FMT_WAN, "决定融资额度安排"),
    ("峰值贷款余额（万元）", "='07_投资收益'!B25", FMT_WAN, "贷款额度 59,366 万元"),
    ("静态投资回收期（月）", "='07_投资收益'!B23", "0", "从拿地起算"),
    ("保本销售均价（元/㎡）", "='07_投资收益'!B26", FMT_INT, "税前利润=0 的盈亏平衡点"),
    ("实现10%净利率所需售价（元/㎡）", "='07_投资收益'!B27", FMT_INT, "与基准售价比较看安全边际"),
]
for i, (name, f, fmt, judge) in enumerate(kpi):
    rr = 14 + i
    ws9.cell(row=rr, column=1, value=name).font = F_N
    c = ws9.cell(row=rr, column=2, value=f); c.font = F_B; c.number_format = fmt
    ws9.cell(row=rr, column=3, value=judge).font = F_NOTE
    for j in range(1, 4):
        ws9.cell(row=rr, column=j).border = BORDER

section(ws9, 26, "三、销售制度情景对比（政策变量：8·28 现房销售新政）", 6)
ws9["A27"] = "指标"; ws9["B27"] = "封顶后预售"; ws9["C27"] = "现房销售"; ws9["D27"] = "回款延迟3个月"; ws9["E27"] = "最大差异"
for j in range(1, 6):
    ws9.cell(row=27, column=j).font = F_HDR; ws9.cell(row=27, column=j).fill = FILL_HDR2
inst = [("财务费用（万元）", 24), ("峰值贷款余额（万元）", 25), ("峰值资金需求（万元）", 26),
        ("追加资本金（万元）", 27), ("全投资IRR（年化）", 29), ("资本金IRR（年化，含追加）", 30), ("销售净利率", 34)]
for i, (name, src_row) in enumerate(inst):
    rr = 28 + i
    ws9.cell(row=rr, column=1, value=name).font = F_N
    for j, colL in zip([2, 3, 4], ["B", "C", "D"]):
        c = ws9.cell(row=rr, column=j, value=f"='08_敏感性分析'!{colL}{src_row}")
        c.number_format = FMT_PCT if src_row in (29, 30, 34) else FMT_WAN
        c.font = F_N
    ws9.cell(row=rr, column=5, value=f"=MAX(B{rr}:D{rr})-MIN(B{rr}:D{rr})").number_format = ws9.cell(row=rr, column=2).number_format
    ws9.cell(row=rr, column=5).font = F_N
    for j in range(1, 6):
        ws9.cell(row=rr, column=j).border = BORDER

section(ws9, 35, "四、三情景对比（售价 / 建安 / 销售周期）", 6)
ws9["A36"] = "情景"; ws9["B36"] = "净利率"; ws9["C36"] = "全投资IRR"; ws9["D36"] = "资本金IRR"; ws9["E36"] = "净利润（万元）"
for j in range(1, 6):
    ws9.cell(row=36, column=j).font = F_HDR; ws9.cell(row=36, column=j).fill = FILL_HDR2
for i in range(3):
    rr = 37 + i
    ws9.cell(row=rr, column=1, value=f"='08_敏感性分析'!A{16+i}").font = F_N
    ws9.cell(row=rr, column=2, value=f"='08_敏感性分析'!H{16+i}").number_format = FMT_PCT
    ws9.cell(row=rr, column=3, value=f"='08_敏感性分析'!I{16+i}").number_format = FMT_PCT
    ws9.cell(row=rr, column=4, value=f"='08_敏感性分析'!J{16+i}").number_format = FMT_PCT
    ws9.cell(row=rr, column=5, value=f"='08_敏感性分析'!G{16+i}").number_format = FMT_WAN
    for j in range(1, 6):
        ws9.cell(row=rr, column=j).border = BORDER

section(ws9, 41, "五、结论要点（基准情景）", 6)
concl = [
    "1. 土地端：P(2026)091号成交楼面价 8,737 元/㎡、溢价率 33.14%，地价房价比约 39.8%；按 21,970 元/㎡ 加权售价（≈22,000 元/㎡）测算，净利润约 1.55 亿元、净利率 11.0%，仅略高于行业 10% 门槛，安全边际偏薄。",
    "2. 售价是最敏感变量：售价每下降 2,000 元/㎡（约 9%），净利率下降约 5.3 个百分点（22,000→20,000 元/㎡ 由 13.1% 降至 7.8%，含财务费用口径为 11.1%→5.6%）；保本售价约 18,295 元/㎡，实现 10% 净利率需约 21,562 元/㎡ —— 必须以低密改善（洋房+叠拼）产品力支撑 21,500 元/㎡ 以上售价。",
    "3. 成本端：建安每上升 500 元/㎡，净利率下降约 1.8 个百分点；精装标准、地下室与景观投入需限额设计。",
    "4. 制度端：若由“封顶后预售”转为“现房销售”，回款整体后移约 10 个月，利息由 3,659 万元升至 5,692 万元，净利润降至 1.39 亿元（净利率 9.9%），全投资 IRR 由 9.6% 降至 6.9%；且开发贷额度（59,366 万元）用尽后出现资金缺口，需追加资本金约 4,800 万元（追加后利息因优先还贷回落至 5,692 万元），资本金 IRR 由 13.1% 降至约 8.6%。回款延迟 3 个月情景利息 4,322 万元、净利率 10.7%、全投资 IRR 8.4%，需追加资本金约 5,351 万元、资本金 IRR 约 11.0%。",
    "5. 决策建议：基准情景（封顶后预售+22,000 元/㎡）：净利润 1.55 亿元、净利率 11.0%、全投资 IRR 9.6%（税后）、资本金 IRR 13.1%、税后 NPV 约 2,835 万元，可投但安全边际有限；若须现房销售，全投资 IRR 降至 6.9%、低于 8% 门槛，且需额外追加约 4,800 万元资本金（资本金 IRR 降至约 8.6%），需通过产品溢价、合作拿地或压缩自有资金占用对冲。三情景中仅乐观情景（售价+10%、建安-5%、18 个月去化）具备充分吸引力（净利率 16.9%），悲观情景净利率仅 2.7%。",
]
for i, t in enumerate(concl):
    c = ws9.cell(row=42 + i, column=1, value=t)
    c.font = F_N
    ws9.merge_cells(start_row=42 + i, start_column=1, end_row=42 + i, end_column=6)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws9.row_dimensions[42 + i].height = 30

ws9["A49"] = "注：以上为教学/可研假设下的静态口径结论，实际投资须以市场调研、税费筹划与尽职调查为准。"
ws9["A49"].font = F_NOTE

ws9.column_dimensions["A"].width = 30
ws9.column_dimensions["B"].width = 16
ws9.column_dimensions["C"].width = 16
ws9.column_dimensions["D"].width = 16
ws9.column_dimensions["E"].width = 18
ws9.column_dimensions["F"].width = 12

wb.save(OUT_RAW)
print("saved raw:", OUT_RAW)

# ---------------- LibreOffice 重算并写回缓存值 ----------------
import shutil
TMP_LO = OUT_DIR / "_lo_tmp"
if TMP_LO.exists():
    shutil.rmtree(TMP_LO)
TMP_LO.mkdir()
import shutil as _sh
_SOFFICE = _sh.which("soffice") or next((x for x in [
    "C:/Program Files/LibreOffice/program/soffice.exe", "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
    "/usr/bin/soffice", "/opt/libreoffice/program/soffice"] if Path(x).exists()), None)
if _SOFFICE is None:
    raise RuntimeError("未找到 LibreOffice（soffice），请安装后重试，或用 Excel 打开 _model_raw.xlsx 手动重算保存")
cmd = [_SOFFICE, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(TMP_LO), str(OUT_RAW)]
subprocess.run(cmd, check=True, timeout=300)
produced = TMP_LO / (OUT_RAW.stem + ".xlsx")
if produced.exists():
    if OUT_FINAL.exists():
        OUT_FINAL.unlink()
    shutil.move(str(produced), str(OUT_FINAL))
    OUT_RAW.unlink()
    shutil.rmtree(TMP_LO)
    print("final:", OUT_FINAL)
else:
    print("LibreOffice 输出未找到，保留 raw 文件")

# 打印 Python 引擎对照
print("\nPython 引擎（基准）:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in eng_base.items()})
print("Python 引擎（悲观）:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in eng_pess.items()})
print("Python 引擎（乐观）:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in eng_opt.items()})
print("现房:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in run_engine(mode="cash").items()})
print("延迟:", {k: (round(v, 4) if isinstance(v, float) else v) for k, v in run_engine(mode="delay", delay=DELAY).items()})