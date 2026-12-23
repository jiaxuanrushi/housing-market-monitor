# -*- coding: utf-8 -*-
"""
models/plot_engine.py
参数化地块测算引擎：一块地 = 一个 YAML（config/projects/*.yaml）。
与 04_Python/09_build_excel_model.py 的 Python 引擎同口径（已在 P2026_091 上逐项对齐：
收入 140,017.7 万元、净利 15,459.6 万元、净利率 11.04%、全投资 IRR 9.64%、资本金 IRR 13.07%）。

用法：
  from plot_engine import PlotModel
  m = PlotModel.from_yaml("config/projects/P2026_091.yaml")
  m.summary()            # 基准情景
  m.run(mode="cash")     # 现房销售情景
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import yaml

MODULE_DIR = Path(__file__).resolve().parents[1]
PROJECTS_DIR = MODULE_DIR / "config" / "projects"

# 默认曲线（与 06_Financial_Model 一致）
DEFAULT_SALES_CURVE = [5, 7, 8, 9, 9, 8, 7, 6, 5, 4.5, 4, 3.5, 3, 3, 3, 2.5, 2.5, 2.5, 2, 2, 1.5, 1.5, 1.5, 1]
DEFAULT_BUILD_CURVE = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 12, 12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1.5, 1, 0.5]


def rescale_curve(w, n: int) -> np.ndarray:
    w = np.asarray(w, dtype=float)
    c = np.cumsum(w) / np.sum(w)
    mid = (np.arange(1, len(w) + 1) - 0.5) / len(w)
    q = (np.arange(1, n + 1) - 0.5) / n
    cq = np.interp(q, mid, c)
    nw = np.diff(np.concatenate([[0], cq]))
    nw = np.clip(nw, 0, None)
    return nw / nw.sum()


def irr_monthly(cfs):
    cfs = np.asarray(cfs, dtype=float)
    f = lambda r: np.sum(cfs / (1 + r) ** np.arange(len(cfs)))
    grid = np.linspace(-0.9, 0.5, 800)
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
    pos = [r for r in roots if r > 0]
    return min(pos) if pos else max(roots)


class PlotModel:
    def __init__(self, cfg: dict):
        self.cfg = cfg
        p = cfg["plot"]
        self.id = p["id"]
        self.name = p.get("name", p["id"])
        self.district = p.get("district", "")
        self.location = p.get("location", "")
        self.transaction_date = str(p.get("transaction_date", ""))
        self.developer = p.get("developer", "")
        self.land_area = float(p["land_area"])
        self.gfa = float(p["gfa"])
        self.land_price = float(p["land_price_wan"])          # 万元
        self.start_price = float(p.get("start_price_wan", p["land_price_wan"]))
        self.far = self.gfa / self.land_area
        self.floor_price = self.land_price * 1e4 / self.gfa     # 元/㎡
        self.premium_rate = (self.land_price / self.start_price - 1) * 100 if self.start_price else 0.0

        c = cfg["cost"]
        self.build_unit = float(c["build_unit"])
        self.other_unit = float(c["other_unit"])
        self.mkt_rate = float(c["mkt_rate"])
        self.vat_rate = float(c["vat_rate"])
        self.lvt_rate = float(c["lvt_rate"])
        self.cit_rate = float(c["cit_rate"])

        f = cfg["finance"]
        self.equity_ratio = float(f["equity_ratio"])
        self.loan_rate = float(f["loan_rate"])
        self.disc_rate = float(f["disc_rate"])

        t = cfg["timeline"]
        self.start_constr = int(t.get("start_constr", 1))
        self.top_out = int(t.get("top_out", 20))
        self.complete = int(t.get("complete", 28))
        self.sales_months = int(t.get("sales_months", 24))
        self.start_presale = int(t.get("start_presale", 21))
        self.start_cash = int(t.get("start_cash", 31))
        self.delay = int(t.get("delay", 3))
        self.dp_ratio = float(t.get("dp_ratio", 0.40))
        self.mortgage_ratio = float(t.get("mortgage_ratio", 0.60))
        self.T = int(t.get("T", 60))
        self.sales_curve = t.get("sales_curve", DEFAULT_SALES_CURVE)
        self.build_curve = t.get("build_curve", DEFAULT_BUILD_CURVE)

        self.products = cfg["products"]                         # list of {name, area, units, price}
        self.sale_area = float(sum(x["area"] * x["units"] for x in self.products))
        self.total_rev = sum(x["area"] * x["units"] * x["price"] for x in self.products) / 1e4   # 万元
        self.wprice = self.total_rev * 1e4 / self.sale_area

    # ------------------------------------------------------------------
    @classmethod
    def from_yaml(cls, path: str | Path) -> "PlotModel":
        with open(path, "r", encoding="utf-8") as fh:
            cfg = yaml.safe_load(fh)
        return cls(cfg)

    @classmethod
    def load_all(cls) -> list["PlotModel"]:
        out = []
        for p in sorted(PROJECTS_DIR.glob("*.yaml")):
            out.append(cls.from_yaml(p))
        return out

    # ------------------------------------------------------------------
    def run(self, price_mult: float = 1.0, cost_mult: float = 1.0, sales_months: int | None = None,
            mode: str = "presale", delay: int | None = None, land_mult: float = 1.0):
        """mode: presale（封顶后预售）| cash（现房销售）| delay（预售+回款延迟）"""
        Tn = self.T
        land = self.land_price * land_mult
        build_total = self.build_unit * cost_mult * self.gfa / 1e4
        other_total = self.other_unit * self.gfa / 1e4
        invest_total = land + build_total + other_total
        equity = invest_total * self.equity_ratio
        loan_cap = invest_total - equity

        n_sales = int(sales_months or self.sales_months)
        w = rescale_curve(self.sales_curve, n_sales)
        price = self.wprice * price_mult
        delay = self.delay if delay is None else delay

        start = self.start_cash if mode == "cash" else self.start_presale
        rev = np.zeros(Tn + 1)
        for k in range(n_sales):
            t = start + k
            if t <= Tn:
                rev[t] = self.sale_area * w[k] * price / 1e4

        cash_in = np.zeros(Tn + 1)
        for t in range(Tn + 1):
            if mode == "presale":
                cash_in[t] = self.dp_ratio * rev[t] + (self.mortgage_ratio * rev[t - 1] if t > 0 else 0)
            elif mode == "cash":
                cash_in[t] = rev[t]
            elif mode == "delay":
                cash_in[t] = (self.dp_ratio * rev[t - delay] if t >= delay else 0) + \
                             (self.mortgage_ratio * rev[t - delay - 1] if t >= delay + 1 else 0)

        land_v = np.zeros(Tn + 1); land_v[0] = land
        build_v = np.zeros(Tn + 1); other_v = np.zeros(Tn + 1)
        bw = np.asarray(self.build_curve, dtype=float)
        bw = bw / bw.sum()
        for i, wt in enumerate(bw):
            t = i + 1
            if t <= Tn:
                build_v[t] = build_total * wt
                other_v[t] = other_total * wt
        mkt = rev * self.mkt_rate
        tax = rev * (self.vat_rate + self.lvt_rate)
        op = cash_in - land_v - build_v - other_v - mkt - tax
        cum_op = np.cumsum(op)

        loan_bal = np.zeros(Tn + 1); cash_bal = np.zeros(Tn + 1); interest = np.zeros(Tn + 1)
        draw = np.zeros(Tn + 1); repay = np.zeros(Tn + 1); dist = np.zeros(Tn + 1); eq_in = np.zeros(Tn + 1)
        topup = np.zeros(Tn + 1)   # 追加资本金：开发贷额度用尽后仍出现的资金缺口，由股东追加投入补足
        eq_in[0] = equity
        eq_cf = np.zeros(Tn + 1)
        for t in range(Tn + 1):
            init_loan = loan_bal[t - 1] if t > 0 else 0
            init_cash = cash_bal[t - 1] if t > 0 else 0
            interest[t] = init_loan * self.loan_rate / 12
            avail = init_cash + eq_in[t] + op[t] - interest[t]
            if avail < 0:
                draw[t] = min(-avail, max(0, loan_cap - init_loan)); repay[t] = 0
            else:
                repay[t] = min(avail, init_loan); draw[t] = 0
            loan_bal[t] = init_loan + draw[t] - repay[t]
            if avail > 0 and loan_bal[t] == 0:
                dist[t] = avail - repay[t]
            # 资金缺口 = 可用现金 + 新增贷款 − 还款 仍为负 → 追加资本金补足（否则现金余额为负＝无成本透支）
            gap = max(0.0, -(avail + draw[t] - repay[t]))
            if gap > 0:
                topup[t] = gap
                eq_in[t] += gap
            cash_bal[t] = avail + draw[t] + topup[t] - repay[t] - dist[t]
            eq_cf[t] = dist[t] - eq_in[t]

        rev_tot = rev.sum()
        pretax = rev_tot - land - build_total - other_total - rev_tot * self.mkt_rate \
            - rev_tot * (self.vat_rate + self.lvt_rate) - interest.sum()
        cit = max(0.0, pretax) * self.cit_rate
        net = pretax - cit
        op_at = op.copy(); op_at[Tn] -= cit
        eq_at = eq_cf.copy(); eq_at[Tn] -= cit
        cum_at = np.cumsum(op_at)
        r_m = (1 + self.disc_rate) ** (1 / 12) - 1
        npv = float(np.sum(op_at / (1 + r_m) ** np.arange(Tn + 1)))
        irr_u = irr_monthly(op_at)
        irr_e = irr_monthly(eq_at)
        return {
            "收入": float(rev_tot), "土地成本": float(land), "建安成本": float(build_total),
            "其他开发成本": float(other_total), "营销管理费用": float(rev_tot * self.mkt_rate),
            "税金": float(rev_tot * (self.vat_rate + self.lvt_rate)), "利息": float(interest.sum()),
            "税前利润": float(pretax), "所得税": float(cit), "净利润": float(net),
            "净利率": float(net / rev_tot), "成本利润率": float(net / (land + build_total + other_total + interest.sum())),
            "峰值资金需求": float(-min(0, cum_op.min())), "峰值贷款": float(loan_bal.max()),
            "追加资本金": float(topup.sum()), "资本金投入合计": float(equity + topup.sum()),
            "全投资IRR": float((1 + irr_u) ** 12 - 1) if irr_u is not None else None,
            "资本金IRR": float((1 + irr_e) ** 12 - 1) if irr_e is not None else None,
            "NPV": npv,
            "静态回收期月": int(np.argmax(cum_at >= 0)) if (cum_at >= 0).any() else None,
        }

    # ------------------------------------------------------------------
    def solve_price(self, target: str = "net_margin", value: float = 0.0) -> float | None:
        """与 06_Financial_Model 07 表同口径的「静态」售价反解（财务费用取基准情景利息合计）：
          税前利润=0：rev = 固定成本÷(1−税率合计)
          净利率=10%：rev = 固定成本÷(1−税率合计−10%/(1−所得税率))
        这样与 Excel 07 表的 18,295 / 21,562 逐元一致（此前二分法含利息反馈，为 18,324 / 21,565）。
        """
        base = self.run()
        fixed = self.land_price + self.build_unit * self.gfa / 1e4 + self.other_unit * self.gfa / 1e4 + base["利息"]
        tax_rate = self.mkt_rate + self.vat_rate + self.lvt_rate
        if target == "net_margin":
            rev = fixed / (1 - tax_rate - value / (1 - self.cit_rate))
        else:
            rev = fixed / (1 - tax_rate)
        return rev / self.sale_area * 1e4

    def solve_land_price(self, target_margin: float = 0.10) -> float | None:
        """求可承受的最高成交总价（万元）：使净利率 = target_margin。"""
        lo, hi = 0.05, 3.0

        def f(mult):
            return self.run(land_mult=mult)["净利率"] - target_margin

        if f(lo) < 0:
            return None
        if f(hi) > 0:
            return self.land_price * hi
        for _ in range(80):
            mid = (lo + hi) / 2
            if f(mid) > 0:
                lo = mid
            else:
                hi = mid
        return self.land_price * (lo + hi) / 2

    # ------------------------------------------------------------------
    def summary(self) -> dict:
        base = self.run()
        cash = self.run(mode="cash")
        delay = self.run(mode="delay", delay=self.delay)
        bp = self.solve_price("pretax_zero")
        p10 = self.solve_price("net_margin", 0.10)
        land_max = self.solve_land_price(0.10)
        out = {
            "id": self.id, "name": self.name, "district": self.district, "location": self.location,
            "transaction_date": self.transaction_date, "developer": self.developer,
            "land_area": self.land_area, "gfa": self.gfa, "far": round(self.far, 2),
            "land_price_yi": round(self.land_price / 1e4, 2), "start_price_yi": round(self.start_price / 1e4, 2),
            "floor_price": round(self.floor_price, 0), "premium_rate": round(self.premium_rate, 2),
            "sale_area": self.sale_area, "wprice": round(self.wprice, 0),
            "total_rev_yi": round(self.total_rev / 1e4, 2),
            "net_margin": round(base["净利率"] * 100, 2),
            "net_profit_yi": round(base["净利润"] / 1e4, 2),
            "irr_unlevered": round(base["全投资IRR"] * 100, 2) if base["全投资IRR"] is not None else None,
            "irr_equity": round(base["资本金IRR"] * 100, 2) if base["资本金IRR"] is not None else None,
            "npv_yi": round(base["NPV"] / 1e4, 2),
            "payback_month": base["静态回收期月"],
            "breakeven_price": round(bp, 0) if bp else None,
            "price_for_10pct": round(p10, 0) if p10 else None,
            "safety_margin_pct": round((self.wprice - p10) / self.wprice * 100, 1) if p10 else None,
            "irr_cash": round(cash["全投资IRR"] * 100, 2) if cash["全投资IRR"] is not None else None,
            "net_margin_cash": round(cash["净利率"] * 100, 2),
            "topup_cash_yi": round(cash["追加资本金"] / 1e4, 2),
            "irr_cash_equity": round(cash["资本金IRR"] * 100, 2) if cash["资本金IRR"] is not None else None,
            "irr_delay": round(delay["全投资IRR"] * 100, 2) if delay["全投资IRR"] is not None else None,
            "topup_delay_yi": round(delay["追加资本金"] / 1e4, 2),
            "irr_delay_equity": round(delay["资本金IRR"] * 100, 2) if delay["资本金IRR"] is not None else None,
            "topup_base_yi": round(base["追加资本金"] / 1e4, 2),
            "max_land_price_yi": round(land_max / 1e4, 2) if land_max else None,
            "max_floor_price": round(land_max * 1e4 / self.gfa, 0) if land_max else None,
            "land_headroom_pct": round((land_max / self.land_price - 1) * 100, 1) if land_max else None,
            "land_cost_ratio": round(self.floor_price / self.wprice * 100, 1),
        }
        return out


if __name__ == "__main__":
    m = PlotModel.from_yaml(PROJECTS_DIR / "P2026_091.yaml")
    s = m.summary()
    for k, v in s.items():
        print(f"{k}: {v}")