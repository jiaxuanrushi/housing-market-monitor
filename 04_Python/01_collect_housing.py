# -*- coding: utf-8 -*-
"""
01_collect_housing.py
任务01：采集武汉市住房和城市更新局「新建商品房成交统计情况」月度页面（2024.01—2026.11，共35个月）。

流程：
  1. 按官方栏目页给定的URL清单逐月下载网页（保存原始HTML到 01_Raw_Data/housing_html/）；
  2. 解析每页的成交统计表（16个统计区域 + 合计行）；
  3. 输出解析后的原始长表 01_Raw_Data/housing_parsed_raw.csv 与来源清单 01_Raw_Data/sources_housing.csv。

运行：python 01_collect_housing.py
"""
import csv
import re
import time
from pathlib import Path

import requests
from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "01_Raw_Data"
HTML_DIR = RAW_DIR / "housing_html"
HTML_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"}

BASE = "https://zgj.wuhan.gov.cn/xxgk/xxgkml/sjfb/spzfxysydjcjb/"

# 官方栏目页（商品住房销（预）售月度监测简报）公布的月度页面URL
URLS = {
    # 2024年（同比基期）
    "2024-01": BASE + "202402/t20240204_2356433.shtml",
    "2024-02": BASE + "202403/t20240307_2369120.shtml",
    "2024-03": BASE + "202404/t20240403_2384167.shtml",
    "2024-04": BASE + "202405/t20240506_2397438.shtml",
    "2024-05": BASE + "202406/t20240606_2412162.shtml",
    "2024-06": BASE + "202407/t20240705_2425191.shtml",
    "2024-07": BASE + "202408/t20240806_2438707.shtml",
    "2024-08": BASE + "202409/t20240909_2452371.shtml",
    "2024-09": BASE + "202410/t20241012_2467761.shtml",
    "2024-10": BASE + "202411/t20241106_2480776.shtml",
    "2024-11": BASE + "202412/t20241209_2495619.shtml",
    "2024-12": BASE + "202501/t20250107_2514165.shtml",
    # 2025年
    "2025-01": BASE + "202502/t20250213_2532337.shtml",
    "2025-02": BASE + "202503/t20250307_2548289.shtml",
    "2025-03": BASE + "202504/t20250403_2562406.shtml",
    "2025-04": BASE + "202505/t20250508_2578447.shtml",
    "2025-05": BASE + "202506/t20250609_2593226.shtml",
    "2025-06": BASE + "202507/t20250704_2605588.shtml",
    "2025-07": BASE + "202508/t20250805_2629560.shtml",
    "2025-08": BASE + "202509/t20250904_2643475.shtml",
    "2025-09": BASE + "202510/t20251009_2656740.shtml",
    "2025-10": BASE + "202511/t20251104_2672116.shtml",
    "2025-11": BASE + "202512/t20251203_2687139.shtml",
    "2025-12": BASE + "202601/t20260105_2706967.shtml",
    # 2026年（截至11月，12月尚未发布）
    "2026-01": BASE + "202602/t20260203_2724298.shtml",
    "2026-02": BASE + "202603/t20260306_2736450.shtml",
    "2026-03": BASE + "202604/t20260403_2749369.shtml",
    "2026-04": BASE + "202605/t20260508_2761711.shtml",
    "2026-05": BASE + "202606/t20260603_2772504.shtml",
    "2026-06": BASE + "202607/t20260703_2816711.shtml",
    "2026-07": BASE + "202608/t20260804_2829221.shtml",
    "2026-08": BASE + "202609/t20260903_2842556.shtml",
    "2026-09": BASE + "202610/t20261010_2858776.shtml",
    "2026-10": BASE + "202611/t20261103_2873424.shtml",
    "2026-11": BASE + "202612/t20261203_2888515.shtml",
}

COLUMNS = [
    "month", "district",
    "housing_units", "housing_area",
    "office_units", "office_area",
    "commercial_units", "commercial_area",
    "other_units", "other_area",
    "total_units", "total_area",
    "is_total", "source_url", "publish_date", "page_title",
]


def num(s: str):
    """把 '1,234.56' 这类文本转为数值；空值返回 None。"""
    s = (s or "").strip().replace(",", "").replace("，", "").replace(" ", "")
    if s in ("", "-", "—", "–", "--"):
        return None
    return float(s)


def fetch(month: str, url: str, retries: int = 4) -> str:
    last_err = None
    for k in range(retries):
        try:
            r = requests.get(url, headers=HEADERS, timeout=45)
            r.encoding = "utf-8"
            if r.status_code == 200 and "成交统计" in r.text:
                return r.text
            last_err = f"HTTP {r.status_code}"
        except Exception as e:  # noqa: BLE001
            last_err = repr(e)
        time.sleep(1.5 * (k + 1))
    raise RuntimeError(f"下载失败 {month} {url}: {last_err}")


def parse_page(html: str, month: str, url: str):
    soup = BeautifulSoup(html, "lxml")
    title = soup.title.get_text(strip=True) if soup.title else ""
    meta_pub = soup.find("meta", attrs={"name": "PubDate"})
    pub = (meta_pub.get("content", "").strip() if meta_pub else "")[:10]

    # 标题中的年月应与清单月份一致
    m = re.search(r"(\d{4})年(\d{1,2})月", title)
    if m and f"{m.group(1)}-{int(m.group(2)):02d}" != month:
        raise ValueError(f"标题年月与URL清单不一致：{month} vs {title}")

    table = None
    for t in soup.find_all("table"):
        txt = t.get_text("", strip=True)
        if "商品住房" in txt and "合计" in txt and "成交套数" in txt:
            table = t
            break
    if table is None:
        raise ValueError(f"{month} 未找到成交统计表")

    records = []
    for tr in table.find_all("tr"):
        cells = [c.get_text(strip=True).replace("\n", "").replace(" ", "") for c in tr.find_all(["td", "th"])]
        if len(cells) < 11:
            continue
        name = cells[0]
        if not (name.endswith("区") or name == "合计"):
            continue  # 表头/注释行
        try:
            vals = [num(x) for x in cells[1:11]]
        except ValueError:
            continue
        rec = {
            "month": month,
            "district": "全市合计" if name == "合计" else name,
            "housing_units": vals[0], "housing_area": vals[1],
            "office_units": vals[2], "office_area": vals[3],
            "commercial_units": vals[4], "commercial_area": vals[5],
            "other_units": vals[6], "other_area": vals[7],
            "total_units": vals[8], "total_area": vals[9],
            "is_total": 1 if name == "合计" else 0,
            "source_url": url,
            "publish_date": pub,
            "page_title": title,
        }
        records.append(rec)
    return records, title, pub


def main():
    parsed_path = RAW_DIR / "housing_parsed_raw.csv"
    sources_path = RAW_DIR / "sources_housing.csv"
    parsed_all, sources = [], []
    for month in sorted(URLS):
        url = URLS[month]
        html = fetch(month, url)
        fpath = HTML_DIR / f"{month}.html"
        fpath.write_text(html, encoding="utf-8")
        recs, title, pub = parse_page(html, month, url)
        parsed_all.extend(recs)
        n_dist = sum(1 for r in recs if not r["is_total"])
        tot = [r for r in recs if r["is_total"]]
        tot_area = tot[0]["total_area"] if tot else None
        sources.append({"month": month, "url": url, "page_title": title, "publish_date": pub,
                        "district_rows": n_dist, "total_area": tot_area,
                        "saved_file": f"01_Raw_Data/housing_html/{month}.html"})
        print(f"{month}: {n_dist}个区域 + 合计, 合计面积={tot_area}, 发布={pub}")
        time.sleep(0.3)

    with open(parsed_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        w.writerows(parsed_all)
    with open(sources_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["month", "url", "page_title", "publish_date", "district_rows", "total_area", "saved_file"])
        w.writeheader()
        w.writerows(sources)
    print(f"\n完成：{len(sources)}个月，{len(parsed_all)}行 -> {parsed_path}")
    print(f"来源清单 -> {sources_path}")


if __name__ == "__main__":
    main()