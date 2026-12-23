# -*- coding: utf-8 -*-
"""
analysis/macro_link.py
宏观联动分析（三件套）：
  1) 事件研究：政策/利率事件前后 3 个月的成交脉冲（同比口径优先，未做季节调整的另列）
  2) 相关与滞后：武汉成交单月同比 vs 全国销售、LPR、房价指数（滞后 0—3 月）
  3) 简单 OLS 弹性 + 情景传导：全国销售同比 → 武汉成交同比 → 2027 成交面积 → 地价承受力

输出：data/processed/macro_event_study.csv、macro_correlation.csv、macro_regression.csv、
      macro_scenarios.csv、output/宏观联动分析.md
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

import numpy as np
import pandas as pd

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
from common import load_sources, rel  # noqa: E402

PROC = MODULE_DIR / "data" / "processed"
OUT = MODULE_DIR / "output"

EVENT_KEYS = ["2024-09-26", "2025-05-20", "2026-08-28"]      # 中央政策 / LPR下调 / 武汉8·28新政


# ---------------------------------------------------------------------
def _shift_month(m: str, k: int) -> str:
    p = pd.Period(m, freq="M") + k
    return str(p)


def event_study(city: pd.DataFrame, events: pd.DataFrame) -> pd.DataFrame:
    s = city.set_index("month")["housing_area_wm"].astype(float)
    rows = []
    for d in EVENT_KEYS:
        ev = events[events["event_date"] == d]
        if ev.empty:
            continue
        m = d[:7]
        pre = [_shift_month(m, k) for k in (-3, -2, -1)]
        post = [_shift_month(m, k) for k in (1, 2, 3)]
        pre_prev = [f"{int(x[:4]) - 1}{x[4:]}" for x in pre]
        post_prev = [f"{int(x[:4]) - 1}{x[4:]}" for x in post]

        def tot(ms):
            v = s.reindex(ms)
            return v.sum() if v.notna().all() else np.nan

        pre_sum, post_sum = tot(pre), tot(post)
        pre_prev_sum, post_prev_sum = tot(pre_prev), tot(post_prev)
        pre_yoy = (pre_sum / pre_prev_sum - 1) * 100 if pd.notna(pre_prev_sum) and pre_prev_sum > 0 else np.nan
        post_yoy = (post_sum / post_prev_sum - 1) * 100 if pd.notna(post_prev_sum) and post_prev_sum > 0 else np.nan
        rows.append({
            "event_date": d, "event_month": m,
            "event": ev["title"].iloc[0], "category": ev["category"].iloc[0],
            "pre_window": f"{pre[0]}~{pre[-1]}", "post_window": f"{post[0]}~{post[-1]}",
            "pre_avg_wm": round(pre_sum / 3, 2) if pd.notna(pre_sum) else np.nan,
            "post_avg_wm": round(post_sum / 3, 2) if pd.notna(post_sum) else np.nan,
            "raw_change_pct": round((post_sum / pre_sum - 1) * 100, 1) if pd.notna(pre_sum) and pre_sum > 0 else np.nan,
            "pre_yoy_pct": round(pre_yoy, 1) if pd.notna(pre_yoy) else np.nan,
            "post_yoy_pct": round(post_yoy, 1) if pd.notna(post_yoy) else np.nan,
            "pulse_pp": round(post_yoy - pre_yoy, 1) if pd.notna(pre_yoy) and pd.notna(post_yoy) else np.nan,
        })
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------
def correlation_table(city: pd.DataFrame) -> pd.DataFrame:
    d = city.set_index("month")
    y = d["housing_area_ytd_yoy"]
    factors = {
        "全国新建商品房销售面积同比（累计）": "national_sales_yoy",
        "全国房地产开发投资同比（累计）": "national_invest_yoy",
        "5年期以上LPR": "lpr_5y",
        "武汉新建商品住宅价格同比": "new_price_yoy",
        "武汉二手住宅价格同比": "second_price_yoy",
        "含住宅用地溢价宗数占比": "land_premium_share",
    }
    rows = []
    for name, col in factors.items():
        for lag in range(0, 4):
            x = d[col].shift(lag)
            m = y.notna() & x.notna()
            n = int(m.sum())
            r = y[m].corr(x[m]) if n >= 10 else np.nan
            rows.append({"factor": name, "col": col, "lag": lag, "n": n,
                         "corr": round(float(r), 3) if pd.notna(r) else np.nan})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------
def ols(y: np.ndarray, X: np.ndarray, names: list[str]):
    X = np.column_stack([np.ones(len(X)), X])
    beta, *_ = np.linalg.lstsq(X, y, rcond=None)
    resid = y - X @ beta
    n, k = X.shape
    s2 = resid @ resid / (n - k)
    cov = s2 * np.linalg.inv(X.T @ X)
    se = np.sqrt(np.diag(cov))
    t = beta / se
    tss = ((y - y.mean()) ** 2).sum()
    r2 = 1 - (resid @ resid) / tss
    adj = 1 - (1 - r2) * (n - 1) / (n - k)
    out = [{"variable": "截距", "coef": beta[0], "se": se[0], "t": t[0]}]
    for nm, b, s_, tt in zip(names, beta[1:], se[1:], t[1:]):
        out.append({"variable": nm, "coef": b, "se": s_, "t": tt})
    return out, n, r2, adj


def regression_table(city: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    d = city.set_index("month").copy()
    d["d_lpr12"] = d["lpr_5y"].diff(12)
    base = d.dropna(subset=["housing_area_ytd_yoy", "national_sales_yoy"])
    rows, summ = [], []
    # 模型 A：单变量
    m1 = base.dropna(subset=["housing_area_ytd_yoy", "national_sales_yoy"])
    o, n, r2, adj = ols(m1["housing_area_ytd_yoy"].values, m1[["national_sales_yoy"]].values,
                        ["全国销售面积同比"])
    rows += [{"model": "A 单变量", **x} for x in o]
    summ.append({"model": "A 单变量", "spec": "武汉成交累计同比 ~ 全国销售面积累计同比", "n": n, "r2": round(r2, 3), "adj_r2": round(adj, 3)})
    # 模型 B：+ 二手房价同比
    m2 = base.dropna(subset=["housing_area_ytd_yoy", "national_sales_yoy", "second_price_yoy"])
    o, n, r2, adj = ols(m2["housing_area_ytd_yoy"].values,
                        m2[["national_sales_yoy", "second_price_yoy"]].values,
                        ["全国销售面积同比", "武汉二手住宅价格同比"])
    rows += [{"model": "B 加价格", **x} for x in o]
    summ.append({"model": "B 加价格", "spec": "武汉成交累计同比 ~ 全国销售同比 + 武汉二手房价同比", "n": n, "r2": round(r2, 3), "adj_r2": round(adj, 3)})
    # 模型 C：+ 12 月 LPR 变动
    m3 = base.dropna(subset=["housing_area_ytd_yoy", "national_sales_yoy", "d_lpr12"])
    o, n, r2, adj = ols(m3["housing_area_ytd_yoy"].values,
                        m3[["national_sales_yoy", "d_lpr12"]].values,
                        ["全国销售面积同比", "5Y LPR 12个月变动（百分点）"])
    rows += [{"model": "C 加利率", **x} for x in o]
    summ.append({"model": "C 加利率", "spec": "武汉成交累计同比 ~ 全国销售同比 + 5Y LPR 12个月变动", "n": n, "r2": round(r2, 3), "adj_r2": round(adj, 3)})
    return pd.DataFrame(rows), pd.DataFrame(summ)


# ---------------------------------------------------------------------
def scenario_table(city: pd.DataFrame, reg: pd.DataFrame, reg_sum: pd.DataFrame) -> pd.DataFrame:
    m1 = reg[reg["model"] == "A 单变量"].set_index("variable")
    a = float(m1.loc["截距", "coef"])
    b = float(m1.loc["全国销售面积同比", "coef"])
    base_111 = float(city.loc[city["month"] <= "2026-11", "housing_area_wm"].tail(11).sum())
    base_annual = base_111 * 12 / 11
    ref_price = 22000.0          # 光谷中心城 091 号地块基准测算加权售价（元/㎡）
    ref_floor = 8737.0           # 091 号成交楼面价（元/㎡）
    scen = [
        ("宽松", -8.0, 1.5, "全国销售降幅收窄至个位数；LPR 再次下调、需求端政策加码"),
        ("基准", -12.0, 0.0, "全国销售延续 2026 年（1—11 月 −14.6%）的温和收敛；价格横盘"),
        ("收紧", -18.0, -3.5, "全国销售加速下探、房价预期转弱"),
    ]
    rows = []
    for name, nat, pchg, note in scen:
        wh = a + b * nat
        area_2027 = base_annual * (1 + wh / 100)
        price_2027 = ref_price * (1 + pchg / 100) * 0.40
        rows.append({
            "scenario": name, "national_sales_yoy": nat, "wh_sales_yoy_model": round(wh, 1),
            "wh_area_2027_wm": round(area_2027, 0), "price_change": pchg,
            "affordable_floor_40pct": round(price_2027, 0),
            "buffer_vs_091_floor": round(price_2027 - ref_floor, 0), "assumption": note,
        })
    out = pd.DataFrame(rows)
    out.attrs["alpha"] = a
    out.attrs["beta"] = b
    out.attrs["base_annual"] = base_annual
    return out


# ---------------------------------------------------------------------
def main():
    cfg = load_sources()
    conn = sqlite3.connect(rel(cfg["paths"]["db"]))
    city = pd.read_csv(PROC / "city_monthly_indicators.csv", dtype={"month": str})
    events = pd.read_sql("SELECT * FROM fact_events", conn)
    conn.close()

    ev = event_study(city, events)
    ev.to_csv(PROC / "macro_event_study.csv", index=False, encoding="utf-8-sig")

    corr = correlation_table(city)
    corr.to_csv(PROC / "macro_correlation.csv", index=False, encoding="utf-8-sig")

    reg, reg_sum = regression_table(city)
    reg.to_csv(PROC / "macro_regression.csv", index=False, encoding="utf-8-sig")
    reg_sum.to_csv(PROC / "macro_regression_summary.csv", index=False, encoding="utf-8-sig")

    sc = scenario_table(city, reg, reg_sum)
    sc.to_csv(PROC / "macro_scenarios.csv", index=False, encoding="utf-8-sig")

    # ---------- markdown 摘要 ----------
    L = ["# 宏观联动分析（武汉楼市 × 宏观背景）", ""]
    L += ["## 一、事件研究：政策/利率事件前后 3 个月成交脉冲", "",
          "| 事件 | 事件月 | 前3月均值(万㎡) | 后3月均值(万㎡) | 原始变动 | 前3月同比 | 后3月同比 | 同比脉冲(pp) |",
          "|---|---|---:|---:|---:|---:|---:|---:|"]
    for _, r in ev.iterrows():
        f = lambda x: "—" if pd.isna(x) else f"{x:.1f}"
        L.append(f"| {r['event']} | {r['event_month']} | {f(r['pre_avg_wm'])} | {f(r['post_avg_wm'])} | {f(r['raw_change_pct'])}% | {f(r['pre_yoy_pct'])}% | {f(r['post_yoy_pct'])}% | {f(r['pulse_pp'])} |")
    L += ["", "> 注：事件月本身不计入前/后窗口；2024-09 事件因缺少 2023 年同期数据，无法计算同比口径，仅列原始变动（含季节因素）。", ""]

    L += ["## 二、相关与滞后（武汉成交累计同比 vs 宏观因子）", "",
          "| 因子 | 滞后0月 | 滞后1月 | 滞后2月 | 滞后3月 | 样本n |", "|---|---:|---:|---:|---:|---:|"]
    piv = corr.pivot_table(index=["factor"], columns="lag", values="corr", sort=False)
    ns = corr.groupby("factor", sort=False)["n"].min()
    for f in piv.index:
        vals = [("—" if pd.isna(piv.loc[f, l]) else f"{piv.loc[f, l]:+.2f}") for l in range(4)]
        L.append(f"| {f} | {vals[0]} | {vals[1]} | {vals[2]} | {vals[3]} | {int(ns[f])} |")
    L += ["", "> 注：样本为 2025-01—2026-11 共 23 个月（同比口径），小样本相关系数仅作方向参考。", ""]

    L += ["## 三、简单 OLS 回归（因变量：武汉商品住房成交面积累计同比 %）", ""]
    for _, s in reg_sum.iterrows():
        sub = reg[reg["model"] == s["model"]]
        L.append(f"**{s['model']}**：{s['spec']}（n={s['n']}，R²={s['r2']:.3f}，调整R²={s['adj_r2']:.3f}）")
        L.append("")
        L.append("| 变量 | 系数 | 标准误 | t 值 |")
        L.append("|---|---:|---:|---:|")
        for _, r in sub.iterrows():
            L.append(f"| {r['variable']} | {r['coef']:.3f} | {r['se']:.3f} | {r['t']:.2f} |")
        L.append("")
    L += ["> 注：无 scipy，未计算 p 值；|t|>2 可粗略视为显著。样本仅 20 余期，回归用于提炼弹性方向，不做因果推断。", ""]

    L += ["## 四、情景传导（2027 年）", "",
          f"模型 A 弹性：武汉成交同比 = {sc.attrs['alpha']:.1f} + {sc.attrs['beta']:.2f} × 全国销售同比；2026 年 1—11 月年化基数 {sc.attrs['base_annual']:.0f} 万㎡。", "",
          "| 情景 | 全国销售同比 | 武汉成交同比(模型) | 2027成交面积(万㎡) | 房价变动假设 | 可承受楼面价(地价房价比40%) | 相对091楼面价安全垫 |",
          "|---|---:|---:|---:|---:|---:|---:|"]
    for _, r in sc.iterrows():
        L.append(f"| {r['scenario']} | {r['national_sales_yoy']:.0f}% | {r['wh_sales_yoy_model']:+.1f}% | {r['wh_area_2027_wm']:,.0f} | {r['price_change']:+.1f}% | {r['affordable_floor_40pct']:,.0f} 元/㎡ | {r['buffer_vs_091_floor']:+,.0f} |")
    L += ["", "> 参考：光谷中心城 091 号地块基准加权售价 22,000 元/㎡、成交楼面价 8,737 元/㎡（地价房价比 39.8%）。", ""]
    (OUT / "宏观联动分析.md").write_text("\n".join(L), encoding="utf-8")

    print(ev.to_string())
    print(reg_sum.to_string())
    print(reg.round(3).to_string())
    print(sc.to_string())


if __name__ == "__main__":
    main()