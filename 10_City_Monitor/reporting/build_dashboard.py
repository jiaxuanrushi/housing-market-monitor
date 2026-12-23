# -*- coding: utf-8 -*-
"""
reporting/build_dashboard.py
武汉楼市月度监测看板（一页 HTML，图片以 base64 内嵌，单文件可直接发送/打开）。
输出：08_Report/武汉楼市月度监测看板_{latest}.html

用法：python reporting/build_dashboard.py
"""
from __future__ import annotations

import base64
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
sys.path.insert(0, str(MODULE_DIR / "reporting"))
from common import load_sources, rel  # noqa: E402
import charts_lib  # noqa: E402

PROC = MODULE_DIR / "data" / "processed"
CHARTS = MODULE_DIR / "output" / "charts"
OUT = MODULE_DIR / "output"


def _b64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("ascii")


def _img(path: Path, cls: str = "chart") -> str:
    return f'<img class="{cls}" src="data:image/png;base64,{_b64(path)}" alt="{path.stem}"/>'


def build():
    cfg = load_sources()
    latest = cfg["city"]["latest"]
    city = pd.read_csv(PROC / "city_monthly_indicators.csv", dtype={"month": str}).set_index("month")
    sc = pd.read_csv(PROC / "city_scorecard.csv")
    dq = pd.read_csv(OUT / "dq_results.csv") if (OUT / "dq_results.csv").exists() else None
    last = city.loc[latest]
    prev = city.loc[str(pd.Period(latest, freq="M") - 1)]
    ytd_area = city.loc["2026-01":latest, "housing_area_wm"].sum()
    ytd_yoy = city.loc[latest, "housing_area_ytd_yoy"]
    land_ytd_cnt = city.loc["2026-01":latest, "land_res_count"].sum()
    land_ytd_amt = city.loc["2026-01":latest, "land_res_amount_yi"].sum()
    prem_ytd = city.loc["2026-01":latest, "land_premium_count"].sum()
    prem_share = prem_ytd / land_ytd_cnt * 100
    land_prev_cnt = city.loc["2025-01":"2025-11", "land_res_count"].sum()
    prem_prev = city.loc["2025-01":"2025-11", "land_premium_count"].sum()
    prem_share_prev = prem_prev / land_prev_cnt * 100  # 同期口径（2025年1—11月）
    row_prev = city.loc["2025-11"] if "2025-11" in city.index else None
    kpi = [
        ("11月商品住房成交面积", f"{last['housing_area_wm']:.1f}", "万㎡",
         f"环比 {last['housing_area_mom']:+.1f}%　同比 {last['housing_area_yoy']:+.1f}%", "down"),
        ("1—11月累计成交面积", f"{ytd_area:,.1f}", "万㎡", f"同比 {ytd_yoy:+.1f}%", "down"),
        ("11月成交套数", f"{int(last['housing_units']):,}", "套", f"套均面积 {last['avg_area']:.1f} ㎡", "neutral"),
        ("新建商品住宅价格指数 · 11月", f"{last['new_price_mom']:.1f}", "上月=100",
         f"同比 {last['new_price_yoy']:.1f}（{last['new_price_yoy'] - 100:+.1f}%）", "down"),
        ("二手住宅价格指数 · 11月", f"{last['second_price_mom']:.1f}", "上月=100",
         f"同比 {last['second_price_yoy']:.1f}（{last['second_price_yoy'] - 100:+.1f}%）", "down"),
        ("5年期以上LPR", f"{last['lpr_5y']:.2f}", "%", "2025-05 下调后连续持平", "neutral"),
        ("全国1—11月销售面积同比", f"{last['national_sales_yoy']:+.1f}", "%",
         f"全国房地产开发投资 {last['national_invest_yoy']:+.1f}%", "down"),
        ("11月含住宅用地成交", f"{last['land_res_amount_yi']:.1f}", "亿元",
         f"{int(last['land_res_count'])} 宗｜{int(last['land_gfa_valid_count'])} 宗有规划建面", "up"),
        ("2026年溢价宗数占比", f"{prem_share:.1f}", "%", f"{int(prem_ytd)} / {int(land_ytd_cnt)} 宗（2025年同期 {prem_share_prev:.1f}%，{int(prem_prev)}/{int(land_prev_cnt)} 宗）", "up"),
        ("潜在供应比（截至10月）", f"{city.loc['2026-10', 'supply_pipeline_ratio']:.2f}", "倍",
         f"近12月土地建面 {city.loc['2026-10', 'land_gfa_12m_wm']:,.0f} ÷ 成交 {city.loc['2026-10', 'housing_area_12m_wm']:,.0f} 万㎡", "neutral"),
    ]

    cards = ""
    for lab, val, unit, sub, tone in kpi:
        cards += f'''
      <div class="kpi {tone}">
        <div class="kpi-label">{lab}</div>
        <div class="kpi-value">{val}<span class="kpi-unit">{unit}</span></div>
        <div class="kpi-sub">{sub}</div>
      </div>'''

    dq_txt = ""
    if dq is not None:
        p = (dq.status == "PASS").sum(); w = (dq.status == "WARN").sum(); f = (dq.status == "FAIL").sum()
        dq_txt = f"数据契约校验 {len(dq)} 项：PASS {p} · WARN {w} · FAIL {f}"

    green = sc[sc["rating"] == "绿灯"]["district"].tolist()
    red = sc[sc["rating"] == "红灯"]["district"].tolist()
    top_note = (f"绿灯（{len(green)}区）：{'、'.join(green)}　｜　红灯（{len(red)}区）：{'、'.join(red)}")

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>武汉楼市月度监测看板 · {latest}</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ margin:0; background:#EEF1F6; color:#1f2a37;
         font-family:"Microsoft YaHei","PingFang SC","Hiragino Sans GB",Arial,sans-serif; }}
  .page {{ max-width:1400px; margin:0 auto; padding:0 26px 34px; }}
  header {{ background:linear-gradient(120deg,#16305c 0%,#1F3864 55%,#2E86AB 100%); color:#fff;
           margin:0 -26px 20px; padding:26px 46px 24px; position:relative; overflow:hidden; }}
  header:after {{ content:""; position:absolute; right:-60px; top:-60px; width:260px; height:260px;
                 border-radius:50%; background:rgba(201,162,39,.22); }}
  .kicker {{ font-size:12px; letter-spacing:2px; color:#E8C869; font-weight:700; }}
  h1 {{ margin:8px 0 6px; font-size:30px; letter-spacing:1px; }}
  .sub {{ font-size:13px; color:#C9D6E8; }}
  .badge {{ display:inline-block; margin-left:12px; padding:3px 10px; border-radius:20px;
           background:rgba(255,255,255,.14); font-size:12px; color:#fff; vertical-align:middle; }}
  .kpis {{ display:grid; grid-template-columns:repeat(5,1fr); gap:12px; margin-bottom:18px; }}
  .kpi {{ background:#fff; border-radius:10px; padding:13px 14px 12px; border-top:4px solid #1F3864;
         box-shadow:0 2px 10px rgba(31,56,100,.07); min-height:104px; }}
  .kpi.down {{ border-top-color:#C0392B; }} .kpi.up {{ border-top-color:#C9A227; }} .kpi.neutral {{ border-top-color:#2E86AB; }}
  .kpi-label {{ font-size:12px; color:#6b7684; margin-bottom:6px; }}
  .kpi-value {{ font-size:30px; font-weight:800; color:#16305c; line-height:1.05; }}
  .kpi-unit {{ font-size:12px; font-weight:500; color:#6b7684; margin-left:5px; }}
  .kpi-sub {{ font-size:11.5px; color:#6b7684; margin-top:6px; }}
  .grid {{ display:grid; grid-template-columns:1fr 1fr; gap:16px; }}
  .panel {{ background:#fff; border-radius:12px; padding:16px 18px 12px; box-shadow:0 2px 10px rgba(31,56,100,.07); }}
  .panel.full {{ grid-column:1 / -1; }}
  .panel h3 {{ margin:0 0 8px; font-size:15px; color:#16305c; }}
  .panel .cap {{ font-size:11.5px; color:#7a8699; margin-top:6px; }}
  .panel img.chart {{ width:100%; height:auto; display:block; }}
  .note {{ background:#fff; border-radius:12px; padding:14px 18px; margin-top:16px; font-size:12.5px; color:#4b5563;
          box-shadow:0 2px 10px rgba(31,56,100,.07); }}
  .note b {{ color:#16305c; }}
  footer {{ margin-top:16px; font-size:11px; color:#8a94a6; line-height:1.7; }}
</style>
</head>
<body>
<header>
  <div class="kicker">WUHAN HOUSING MARKET MONTHLY MONITOR ｜ 城市行情监测</div>
  <h1>武汉楼市月度监测看板<span class="badge">2026年11月 / 2026Q4</span></h1>
  <div class="sub">数据截至 {latest} ｜ 指标口径：商品住房（住宅）成交 · 含住宅用地 · 70城价格指数 · 全国房地产 · LPR ｜ 自动生成 {datetime.now():%Y-%m-%d %H:%M}</div>
</header>

<div class="page">
  <div class="kpis">{cards}
  </div>

  <div class="grid">
    <div class="panel full">
      <h3>① 全市成交：前高后低，11月同比 −41.5% 是“高基数 + 现房销售新政”叠加的结果</h3>
      {_img(CHARTS / "d1_sales_trend.png")}
      <div class="cap">注：2025年12月（318.9万㎡）与2026年3月（148.8万㎡）为集中网签的高基数月份；红色点线为单月同比。</div>
    </div>

    <div class="panel">
      <h3>② 区域格局：东湖高新区独大，份额一年 +14.3pp（其中 3 月集中网签 4,046 套、占 25.4%）</h3>
      {_img(CHARTS / "d2_district_share.png")}
      <div class="cap">16区中 7 区为绿灯（{('、'.join(green[:4]))} 等），{len(red)} 区为红灯（{('、'.join(red[:4]))} 等）；东湖高新区套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡（全市 118.3 ㎡ 为结构性回升）——详见“16区健康度评分卡”。</div>
    </div>

    <div class="panel">
      <h3>③ 宏观联动：武汉累计同比（−3.9%）显著好于全国（−14.6%）</h3>
      {_img(CHARTS / "d3_macro_link.png")}
      <div class="cap">5年期以上LPR 自 2025-05 下调 10bp 至 3.5% 后持平；全国 1 月无单独发布（1—2 月合并）。</div>
    </div>

    <div class="panel">
      <h3>④ 价格：新房同比接近回正（−0.4%），二手房同比仍 −4.1%</h3>
      {_img(CHARTS / "d4_price_index.png")}
      <div class="cap">来源：国家统计局 70 个大中城市商品住宅销售价格指数（武汉）。</div>
    </div>

    <div class="panel">
      <h3>⑤ 土地：量缩价升、溢价集中在光谷核心地块</h3>
      {_img(CHARTS / "d5_land_monthly.png")}
      <div class="cap">注：2026-11 补录的 17 宗含住宅地块中 15 宗缺规划建面，当月楼面价仅在 2 宗有建面地块（133/132 号）上计算。</div>
    </div>

    <div class="panel full">
      <h3>⑥ 16区楼市健康度评分卡（需求规模 20% · 需求动能 25% · 份额变化 10% · 土地热度 20% · 供应健康度 15% · 改善度 10%）</h3>
      {_img(CHARTS / "scorecard.png")}
      <div class="cap">{top_note}。评分采用 16 区百分位标准化，阈值与权重见 analysis/scorecard.py，可按城市调整。</div>
    </div>
  </div>

  <div class="note">
    <b>本月一句话：</b>2026 年 1—11 月全市商品住房成交 938.7 万㎡（−3.9%），新房价格同比收窄至 −0.4%——
    <b>“价格筑底、总量弱平衡、区域极度分化”</b>；东湖高新区以 20.3% 的份额和 38.1 亿元的土地成交额成为唯一“量价地”三热区域，
    土地端 11 月再现 133 号（溢价 62.27%、楼面价 16,504 元/㎡）与 132 号（溢价 12.37%、楼面价 7,405 元/㎡）的分化定价。<br/>
    <b>两处口径提醒：</b>① 东湖高新区 1—11 月 15,958 套中 3 月单月 4,046 套（占 25.4%）、套均由 125.5 ㎡（2025年1—11月）降至 119.6 ㎡，放量含集中网签、不能读作“改善需求旺盛”；② 含住宅用地溢价占比 16.3% 的同期基数为 2025 年 1—11 月 9.7%（6/62 宗），2025 年 12 月单月集中成交 85 宗（438.2 亿元），跨年比较须用同期口径。
  </div>

  <footer>
    数据来源：武汉市住房和城市更新局（商品住房成交月度统计）｜武汉市自然资源和城乡建设局（土地成交信息表）｜中国土地市场网（成交公示补录）｜
    国家统计局（70 个大中城市房价指数、全国房地产市场基本情况）｜中国人民银行（LPR）｜武汉市统计局（统计公报）。<br/>
    {dq_txt} ｜ 生成脚本：10_City_Monitor/reporting/build_dashboard.py ｜ 说明：售价类指标为指数口径；本看板为研究用途，不构成投资建议。
  </footer>
</div>
</body>
</html>"""

    out_dir = rel(cfg["paths"]["report_dir"])
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"武汉楼市月度监测看板_{latest}.html"
    out.write_text(html, encoding="utf-8")
    print("dashboard saved:", out, f"({out.stat().st_size / 1024:.0f} KB)")
    return out


if __name__ == "__main__":
    charts_lib.build_all()
    build()