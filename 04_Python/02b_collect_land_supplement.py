# -*- coding: utf-8 -*-
"""
02b_collect_land_supplement.py
补充采集：官方「成交信息表」栏目目前只发布到 2026年第16号（成交时间截至2026-09-11），
2026-09-12 至 2026-11-30 之间成交的地块，改由中国土地市场网「成交公示」页面补录。
（对应原始网页已保存于 01_Raw_Data/land_supplement_html/，本脚本只做本地解析。）

输出：01_Raw_Data/land_supplement_parsed.csv
"""
import re
from pathlib import Path

import pandas as pd
from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "01_Raw_Data"
SUP_HTML = RAW / "land_supplement_html"

FILES = {
    "landchina_20261016_21hao.html": ("2026-10-16", "武告字[2026]21号", ""),
    "landchina_20261113_28hao.html": ("2026-11-13", "武告字[2026]28号", ""),
    "landchina_20261124_132hao.html": ("2026-11-24", "武告字[2026]30号", ""),
    "landchina_20261124.html": ("2026-11-24", "武告字[2026]30号", ""),
}


def parse_page(path: Path):
    html = path.read_text(encoding="utf-8")
    soup = BeautifulSoup(html, "lxml")
    txt = soup.get_text("\n", strip=True)
    m = re.search(r"武告字[\[\(]?(\d{4})[\]\)]?\s*(\d+)\s*号", txt)
    ann = f"武告字[{m.group(1)}]{m.group(2)}号" if m else ""
    out = []
    for block in txt.split("宗地编号：")[1:]:
        seg = block.split("备注：")[0]
        lines = [x.strip() for x in seg.split("\n") if x.strip()]
        # lines: [编号, "宗地总面积：", val, "宗地坐落：", val, "年限：", val, "土地用途：", val, "项目名称：", val(可空), "成交价：", val, "受让单位：", val]
        d = {}
        key_map = {"宗地总面积": "area_ha", "宗地坐落": "location", "年限": "term",
                   "土地用途": "land_use", "成交价": "price_wan", "受让单位": "developer"}
        cur = None
        for ln in lines[1:]:
            k = ln.rstrip("：").rstrip(":")
            if k in key_map:
                cur = key_map[k]
                continue
            if cur and cur not in d:
                d[cur] = ln
                cur = None
        d["land_id_raw"] = lines[0]
        d["announcement"] = ann
        out.append(d)
    return out


def main():
    rows = []
    for fn, (dt, ann_hint, note) in FILES.items():
        p = SUP_HTML / fn
        if not p.exists():
            print("缺少文件", p)
            continue
        recs = parse_page(p)
        for r in recs:
            r["transaction_date"] = dt
            r["announcement"] = r.get("announcement") or ann_hint
            r["source_url"] = "https://landchina.mnr.gov.cn/land/cjgs/pmcr/"
            r["note"] = note
            rows.append(r)
        print(fn, len(recs), "条")
    df = pd.DataFrame(rows)
    keep = ["announcement", "land_id_raw", "location", "area_ha", "term", "land_use", "price_wan", "developer",
            "transaction_date", "source_url", "note"]
    df = df.reindex(columns=keep)
    df.to_csv(RAW / "land_supplement_parsed.csv", index=False, encoding="utf-8-sig")
    print("合计", len(df), "条 ->", RAW / "land_supplement_parsed.csv")


if __name__ == "__main__":
    main()