# -*- coding: utf-8 -*-
"""
02_collect_land.py
任务02：采集武汉市自然资源和城乡建设局「土地交易市场—成交结果」中
2025年、2026年各号公告成交信息表（原始网页保存到 01_Raw_Data/land_html/），
并解析为原始长表 01_Raw_Data/land_parsed_raw.csv 与来源清单 01_Raw_Data/sources_land.csv。

运行：python 02_collect_land.py
"""
import csv
import re
import time
from pathlib import Path

import requests
from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "01_Raw_Data"
HTML_DIR = RAW_DIR / "land_html"
HTML_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"}
LIST_BASE = "https://zrzyhgh.wuhan.gov.cn/bsfw_18/blcxfw/blcxfw_tdl/tdjysc/cjxx/"


def get(url: str, retries: int = 4) -> str:
    last = None
    for k in range(retries):
        try:
            r = requests.get(url, headers=HEADERS, timeout=45)
            r.encoding = "utf-8"
            if r.status_code == 200:
                return r.text
            last = f"HTTP {r.status_code}"
        except Exception as e:  # noqa: BLE001
            last = repr(e)
        time.sleep(1.5 * (k + 1))
    raise RuntimeError(f"下载失败 {url}: {last}")


def collect_listing():
    """翻页读取成交结果栏目，收集2025年、2026年公告的成交信息表链接。"""
    items = []
    for i in range(0, 20):
        url = LIST_BASE if i == 0 else LIST_BASE + f"index_{i}.shtml"
        html = get(url)
        soup = BeautifulSoup(html, "lxml")
        page_items = []
        for a in soup.find_all("a"):
            t = a.get_text(strip=True)
            h = a.get("href", "")
            if "成交信息表" in t and h.endswith(".shtml"):
                page_items.append((t, h))
        if not page_items:
            break
        years = {re.match(r"(\d{4})年", t).group(1) for t, _ in page_items if re.match(r"(\d{4})年", t)}
        for t, h in page_items:
            m = re.match(r"(\d{4})年第(\d+)号", t)
            if m and m.group(1) in ("2025", "2026"):
                items.append({"title": t, "href": h, "list_url": url, "list_page": i})
        print(f"列表页 {i}: {len(page_items)}条, 年份={sorted(years)}")
        if years and max(years) < "2025":
            break
        time.sleep(0.2)
    seen, uniq = set(), []
    for it in items:
        if it["href"] not in seen:
            seen.add(it["href"])
            uniq.append(it)
    return uniq


def clean(s: str) -> str:
    return re.sub(r"\s+", "", s or "")


def parse_land_page(html: str):
    soup = BeautifulSoup(html, "lxml")
    title = soup.title.get_text(strip=True) if soup.title else ""
    meta_pub = soup.find("meta", attrs={"name": "PubDate"}) or soup.find("meta", attrs={"name": "pubdate"})
    pub = (meta_pub.get("content", "").strip() if meta_pub else "")
    if not pub:
        m = re.search(r"(20\d{2}-\d{2}-\d{2})\s+\d{2}:\d{2}", soup.get_text(" "))
        pub = m.group(1) if m else ""

    table = None
    for t in soup.find_all("table"):
        head = t.get_text("", strip=True)
        if "地块编号" in head and "成交价" in head:
            table = t
            break
    if table is None:
        return [], title, pub

    rows = []
    for tr in table.find_all("tr"):
        cells = [clean(c.get_text()) for c in tr.find_all(["td", "th"])]
        if len(cells) < 10:
            continue
        if "地块编号" in cells[1] or cells[0] == "序号":
            continue
        rows.append(cells)
    return rows, title, pub


RAW_COLS = ["announcement", "seq", "land_id_raw", "developer_raw", "location", "land_area_raw",
            "land_use_raw", "planned_gfa_raw", "term_raw", "transfer_method", "starting_price_raw",
            "transaction_price_raw", "transaction_date_raw", "source_url", "publish_date", "page_title"]


def main():
    items = collect_listing()
    print(f"共收集到 {len(items)} 个 2025/2026 年成交信息表链接")
    all_rows, sources = [], []
    for it in items:
        url = LIST_BASE + it["href"].lstrip("./")
        fname = it["href"].split("/")[-1].replace(".shtml", ".html")
        fpath = HTML_DIR / fname
        html = get(url)
        fpath.write_text(html, encoding="utf-8")
        rows, title, pub = parse_land_page(html)
        ann = re.match(r"(\d{4}年第\d+号)", it["title"])
        ann = ann.group(1) if ann else it["title"]
        for r in rows:
            if len(r) >= 12:
                all_rows.append(dict(zip(RAW_COLS, [ann] + r[:12] + [url, pub, title])))
            else:
                all_rows.append({"announcement": ann, "seq": r[0], "land_id_raw": r[1] if len(r) > 1 else "",
                                 "raw_row": " | ".join(r), "source_url": url, "publish_date": pub, "page_title": title})
        sources.append({"announcement": ann, "title": it["title"], "url": url, "publish_date": pub,
                        "rows_parsed": len(rows), "saved_file": f"01_Raw_Data/land_html/{fname}"})
        print(f"{it['title']}: {len(rows)}行, 发布={pub}")
        time.sleep(0.2)

    with open(RAW_DIR / "land_parsed_raw.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=RAW_COLS + ["raw_row"])
        w.writeheader()
        w.writerows(all_rows)
    with open(RAW_DIR / "sources_land.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["announcement", "title", "url", "publish_date", "rows_parsed", "saved_file"])
        w.writeheader()
        w.writerows(sources)
    print(f"\n完成：{len(items)}张成交信息表, {len(all_rows)}行")


if __name__ == "__main__":
    main()