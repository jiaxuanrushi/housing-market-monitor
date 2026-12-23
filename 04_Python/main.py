# -*- coding: utf-8 -*-
"""
main.py — 一键执行完整流程
用法：
    python main.py                # 全流程（含重新下载官方原始网页，约 2—4 分钟）
    python main.py --skip-collect # 跳过 01/02/02b 联网采集，直接用 01_Raw_Data 中的原始网页/解析结果
    python main.py --only 06,07   # 只跑指定前缀的步骤

步骤：
  01_collect_housing.py          住宅月度成交数据采集（35个月）
  02_collect_land.py             土地成交信息表采集（2025—2026）
  02b_collect_land_supplement.py 土地成交公示补录解析
  03_clean_data.py               数据清洗与标准化
  04_validate.py                 数据质量核验 -> 09_Documentation/数据质量核验报告.md
  05_build_database.py           建 SQLite 库 + 导出 Excel 数据表
  06_market_analysis.py          住宅市场分析
  07_land_analysis.py            土地市场分析
  08_visualization.py            10 张核心图表 -> 07_Charts/
  ../05_SQL/run_all_queries.py   12 道 SQL 商业分析题 -> 05_SQL/results/
  09_build_excel_model.py        Excel 投资动态测算模型 -> 06_Financial_Model/
  10_build_ppt.py                18 页专题研究 PPT 及 PDF -> 08_Report/
"""
import argparse
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
STEPS = [
    ("01", "01_collect_housing.py"),
    ("02", "02_collect_land.py"),
    ("02b", "02b_collect_land_supplement.py"),
    ("03", "03_clean_data.py"),
    ("04", "04_validate.py"),
    ("05", "05_build_database.py"),
    ("06", "06_market_analysis.py"),
    ("07", "07_land_analysis.py"),
    ("08", "08_visualization.py"),
    ("sql", "../05_SQL/run_all_queries.py"),
    ("09", "09_build_excel_model.py"),
    ("10", "10_build_ppt.py"),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-collect", action="store_true", help="跳过联网采集步骤（01/02/02b）")
    ap.add_argument("--only", default="", help="只执行指定前缀，逗号分隔，如 06,07")
    args = ap.parse_args()
    only = {x.strip() for x in args.only.split(",") if x.strip()}

    for key, script in STEPS:
        if args.skip_collect and key in ("01", "02", "02b"):
            print(f"[跳过] {key} {script}（--skip-collect）")
            continue
        if only and key not in only:
            continue
        path = (HERE / script).resolve()
        print(f"\n========== [{key}] {path.name} ==========")
        r = subprocess.run([sys.executable, str(path)], cwd=str(path.parent))
        if r.returncode != 0:
            print(f"步骤 {key} 失败，退出码 {r.returncode}")
            sys.exit(r.returncode)
    print("\n✅ 全流程执行完毕。")


if __name__ == "__main__":
    main()