# -*- coding: utf-8 -*-
"""
10_City_Monitor/run_all.py
城市行情监测体系一键运行：
  默认（离线）：用已存档数据重跑 数仓 → 指标 → 评分卡 → 宏观联动 → 数据契约 → 比选 → 看板 → 季报
  加 --online ：先联网更新宏观数据（70城/全国/LPR/武汉公报）并检查住宅月报是否有新一期

用法：
  python run_all.py            # 离线全流程（约 1—2 分钟）
  python run_all.py --online   # 先联网采集，再全流程
  python run_all.py --skip-ppt # 跳过 PPT（只出数仓/指标/看板）
"""
from __future__ import annotations

import argparse
import subprocess
import sys
import time
from pathlib import Path

MODULE_DIR = Path(__file__).resolve().parent

OFFLINE_STEPS = [
    ("① 建数仓（维度+事实+长表框架）", "warehouse/build_warehouse.py"),
    ("② 指标层（全市/分区月度指标 → fact_metrics）", "analysis/indicators.py"),
    ("③ 16区健康度评分卡", "analysis/scorecard.py"),
    ("④ 宏观联动（事件研究/相关/回归/情景）", "analysis/macro_link.py"),
    ("⑤ 数据契约校验", "warehouse/dq_check.py"),
    ("⑥ 拿地比选 + 机会地图", "models/compare_plots.py"),
    ("⑦ 月度看板（HTML）", "reporting/build_dashboard.py"),
    ("⑧ 季度研判 PPT + PDF", "reporting/build_quarter_ppt.py"),
]
ONLINE_STEPS = [
    ("⓪a 宏观数据采集（70城/全国/LPR/武汉统计公报）", "etl/collect_macro.py"),
    ("⓪b 住宅月报增量发现", "etl/collect_housing_update.py"),
]


def run(script: str) -> None:
    t0 = time.time()
    print(f"\n>>> {script}")
    r = subprocess.run([sys.executable, str(MODULE_DIR / script)], cwd=str(MODULE_DIR))
    if r.returncode != 0:
        raise SystemExit(f"[FAILED] {script} (exit {r.returncode})")
    print(f"    done in {time.time() - t0:.1f}s")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--online", action="store_true", help="先联网更新宏观与住宅月报增量")
    ap.add_argument("--skip-ppt", action="store_true", help="跳过季度研判 PPT")
    args = ap.parse_args()

    steps = list(OFFLINE_STEPS)
    if args.online:
        steps = ONLINE_STEPS + steps
    if args.skip_ppt:
        steps = [s for s in steps if "build_quarter_ppt" not in s[1]]
    for title, script in steps:
        print(f"\n==== {title} ====")
        run(script)
    print("\nAll done. 交付物：08_Report/ 月度看板 HTML · 季度研判 PPT/PDF；10_City_Monitor/output/ 拿地比选表、图表、数据质量报告")


if __name__ == "__main__":
    main()