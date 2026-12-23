# -*- coding: utf-8 -*-
"""
etl/collect_housing_update.py
住宅月度成交「增量发现」：扫描武汉市住房和城市更新局官方栏目页，
对比库内最新月份，若出现新一期《新建商品房成交统计情况》：
  1) 下载原始页 → data/raw/housing_update/{YYYY-MM}.html
  2) 复用 04_Python/01_collect_housing.py 的解析函数解析 → data/processed/housing_update_new.csv（追加）
  3) 打印提示：把新月份合并进 02_Clean_Data 后重跑 warehouse/build_warehouse.py

每月初官方发布后运行一次即可。用法：python etl/collect_housing_update.py
"""
from __future__ import annotations

import importlib.util
import re
import sys
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
from common import SourceLog, clean_text, fetch, load_sources, rel, snapshot, soup_of  # noqa: E402

RAW = MODULE_DIR / "data" / "raw" / "housing_update"
PROC = MODULE_DIR / "data" / "processed"


def _load_parser():
    """加载 04_Python/01_collect_housing.py 中的 parse_page（避免重复维护解析逻辑）。"""
    p = MODULE_DIR.parent / "04_Python" / "01_collect_housing.py"
    spec = importlib.util.spec_from_file_location("collect_housing_legacy", p)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)  # type: ignore[union-attr]
    return mod.parse_page


def main():
    cfg = load_sources()
    inc = cfg["sources"]["housing_monthly"]["incremental"]
    log = SourceLog()
    r = fetch(inc["column_url"])
    r.encoding = "utf-8"
    soup = soup_of(r.text)
    found: dict[str, str] = {}
    for a in soup.find_all("a"):
        t = clean_text(a.get_text())
        h = a.get("href", "")
        m = re.search(r"(\d{4})年(\d{1,2})月新建商品房成交统计情况", t)
        if m and h:
            found[f"{m.group(1)}-{int(m.group(2)):02d}"] = urljoin(inc["column_url"], h)

    hist = pd.read_csv(rel(cfg["sources"]["housing_monthly"]["csv"]), dtype={"month": str})
    have = set(hist["month"].unique())
    latest = max(have)
    new = sorted(set(found) - have)
    print(f"官方栏目页发现 {len(found)} 期（{min(found)} ~ {max(found)}）；库内最新 {latest}")
    if not new:
        log.add("housing_update", latest, inc["column_url"], "NO_NEW", 0, "无新月份")
        print("无新月份，无需更新。")
        return

    parse_page = _load_parser()
    RAW.mkdir(parents=True, exist_ok=True)
    new_rows = []
    for m in new:
        url = found[m]
        rr = fetch(url)
        rr.encoding = "utf-8"
        snapshot(rr.text, RAW / f"{m}.html")
        recs, title, pub = parse_page(rr.text, m, url)
        new_rows.extend(recs)
        log.add("housing_update", m, url, "NEW_MONTH", len(recs), title[:60])
        print(f"  新月份 {m}: {len(recs)} 行（含合计） | {title[:40]}")
    out = PROC / "housing_update_new.csv"
    df_new = pd.DataFrame(new_rows)
    if out.exists():
        old = pd.read_csv(out, dtype=str)
        df_new = pd.concat([old, df_new.astype(str)], ignore_index=True).drop_duplicates(["month", "district"], keep="last")
    df_new.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"已写入 {out}（{len(df_new)} 行）。下一步：合并进 02_Clean_Data 后重跑 warehouse/build_warehouse.py")


if __name__ == "__main__":
    main()