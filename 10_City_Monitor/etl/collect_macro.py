# -*- coding: utf-8 -*-
"""
etl/collect_macro.py
宏观数据采集（配置驱动，可迁移到其他城市：改 config/sources.yaml 即可）：
  1) 国家统计局·70 个大中城市商品住宅销售价格变动情况 → 目标城市（武汉）的新房/二手价格指数
  2) 国家统计局·全国房地产市场基本情况 → 全国销售、投资、新开工、待售、到位资金（累计值 + 同比）
  3) 中国人民银行·LPR 公告 → 1 年期 / 5 年期以上 LPR 月度序列
  4) 武汉市统计局·国民经济和社会发展统计公报 → GDP、常住人口、城镇化率、居民收入、房地产投资等年度序列

用法：
  python etl/collect_macro.py            # 采集全部（原始页快照到 data/raw/，解析结果写 data/processed/）
  python etl/collect_macro.py --only 70city
  python etl/collect_macro.py --refresh  # 忽略本地快照，强制联网重抓
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (MODULE_DIR, SourceLog, clean_text, fetch, load_sources,  # noqa: E402
                    rel, snapshot, soup_of, to_float)

RAW = MODULE_DIR / "data" / "raw"
PROC = MODULE_DIR / "data" / "processed"


# =====================================================================
# 国家统计局：列表页 → 月度发布链接
# =====================================================================
def crawl_nbs_list(src: dict) -> dict[str, str]:
    """返回 {标题: 绝对URL}，同时按标题关键词过滤。"""
    out: dict[str, str] = {}
    base = src["list_url"]
    pattern = src.get("list_page_pattern", "index_{page}.html")
    for page in range(0, int(src.get("max_pages", 30))):
        url = base if page == 0 else urljoin(base, pattern.format(page=page))
        try:
            r = fetch(url)
        except Exception:  # noqa: BLE001
            break
        r.encoding = "utf-8"
        soup = soup_of(r.text)
        for a in soup.find_all("a"):
            t = clean_text(a.get_text())
            h = a.get("href", "")
            if src["title_pattern"] in t and h.endswith(".html"):
                out.setdefault(t, urljoin(url, h))
    return out


# =====================================================================
# 1) 70 城房价指数（目标城市）
# =====================================================================
def period_70city(title: str) -> str | None:
    m = re.search(r"(\d{4})年(\d{1,2})月份70个大中城市", title)
    return f"{m.group(1)}-{int(m.group(2)):02d}" if m else None


def parse_70city(html: str, city: str) -> dict:
    """解析表1（新建商品住宅）与表2（二手住宅）中目标城市所在行。"""
    soup = soup_of(html)
    tables = soup.find_all("table")
    res: dict = {}

    def scan(table):
        found = None
        for tr in table.find_all("tr"):
            cells = [clean_text(c.get_text()) for c in tr.find_all(["td", "th"])]
            n = len(cells)
            # 1 月发布不含“1—N 月平均”列：每城市 3 列（一行 6 列）；其余月份每城市 4 列（一行 8 列）
            if n >= 8 and n % 4 == 0:
                chunk = 4
            elif n >= 6 and n % 3 == 0:
                chunk = 3
            else:
                continue
            for off in range(0, n, chunk):
                name = cells[off]
                if name == city:
                    vals = [to_float(x) for x in cells[off + 1: off + chunk]]
                    if len(vals) >= 2 and all(v is not None for v in vals[:2]):
                        found = [vals[0], vals[1], vals[2] if chunk == 4 else None]
        return found

    for idx, key in [(0, "new"), (1, "second")]:
        if idx < len(tables):
            v = scan(tables[idx])
            if v:
                res[f"{key}_mom"], res[f"{key}_yoy"], res[f"{key}_ytd"] = v
    return res


def collect_70city(cfg: dict, log: SourceLog, refresh: bool = False) -> pd.DataFrame:
    src = cfg["sources"]["nbs_70city"]
    city = src["target_city"]
    links = crawl_nbs_list(src)
    rows = []
    for title, url in sorted(links.items()):
        period = period_70city(title)
        if not period or period < src["since"]:
            continue
        raw_path = RAW / "nbs_70city" / f"{period}.html"
        try:
            if raw_path.exists() and not refresh:
                html = raw_path.read_text(encoding="utf-8", errors="ignore")
            else:
                r = fetch(url)
                r.encoding = "utf-8"
                html = r.text
                snapshot(html, raw_path)
            rec = parse_70city(html, city)
            if not rec:
                log.add("nbs_70city", period, url, "PARSE_FAIL", 0)
                continue
            rec.update({"period": period, "city": city, "source_url": url})
            rows.append(rec)
            log.add("nbs_70city", period, url, "OK", 1)
        except Exception as e:  # noqa: BLE001
            log.add("nbs_70city", period, url, "FAIL", 0, str(e)[:120])
    df = pd.DataFrame(rows).sort_values("period").reset_index(drop=True)
    cols = ["period", "city", "new_mom", "new_yoy", "new_ytd", "second_mom", "second_yoy", "second_ytd", "source_url"]
    df = df.reindex(columns=cols)
    df.to_csv(PROC / src["parsed_csv"], index=False, encoding="utf-8-sig")
    return df


# =====================================================================
# 2) 全国房地产市场基本情况
# =====================================================================
def period_national(title: str) -> str | None:
    m = re.search(r"(\d{4})年1—(\d{1,2})月份", title)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    m = re.search(r"(\d{4})年上半年", title)
    if m:
        return f"{m.group(1)}-06"
    m = re.search(r"(\d{4})年全国", title)
    if m:
        return f"{m.group(1)}-12"
    return None


def _num_rows(table) -> list[list[str]]:
    rows = []
    for tr in table.find_all("tr"):
        cells = [clean_text(c.get_text()) for c in tr.find_all(["td", "th"])]
        if cells:
            rows.append(cells)
    return rows


def parse_national(html: str) -> dict:
    soup = soup_of(html)
    target = None
    for t in soup.find_all("table"):
        txt = clean_text(t.get_text())
        if "房地产开发投资（亿元）" in txt and "新建商品房销售面积" in txt:
            target = t
            break
    res: dict = {}
    if target is None:
        return res
    rows = _num_rows(target)
    specs = [
        ("房地产开发投资", "invest", "yi", True),
        ("房屋新开工面积", "new_start", "wm", True),
        ("房屋竣工面积", "completed", "wm", True),
        ("新建商品房销售面积", "sales_area", "wm", True),
        ("新建商品房销售额", "sales_amt", "yi", True),
        ("商品房待售面积", "inventory", "wm", True),
        ("房地产开发企业本年到位资金", "funding", "yi", False),
        ("二手房交易网签面积", "secondhand_area", "wm", False),
    ]
    for label, key, unit, has_resi in specs:
        for i, r in enumerate(rows):
            if len(r) >= 3 and r[0].startswith(label):
                res[f"{key}_{unit}"] = to_float(r[1])
                res[f"{key}_yoy"] = to_float(r[2])
                if has_resi and i + 1 < len(rows) and rows[i + 1][0].startswith("其中：住宅"):
                    res[f"resi_{key}_{unit}"] = to_float(rows[i + 1][1])
                    res[f"resi_{key}_yoy"] = to_float(rows[i + 1][2])
                break
    # 中部地区销售（表3）
    for t in soup.find_all("table"):
        txt = clean_text(t.get_text())
        if "中部地区" in txt and "新建商品房销售额" in txt and "房地产开发投资" not in txt:
            for r in _num_rows(t):
                if r and r[0] == "中部地区" and len(r) >= 5:
                    res["central_sales_area_wm"] = to_float(r[1])
                    res["central_sales_area_yoy"] = to_float(r[2])
                    res["central_sales_amt_yi"] = to_float(r[3])
                    res["central_sales_amt_yoy"] = to_float(r[4])
                    break
            break
    return res


def collect_national(cfg: dict, log: SourceLog, refresh: bool = False) -> pd.DataFrame:
    src = cfg["sources"]["nbs_national"]
    links = crawl_nbs_list(src)
    rows = []
    for title, url in sorted(links.items()):
        period = period_national(title)
        if not period or period < src["since"]:
            continue
        raw_path = RAW / "nbs_national" / f"{period}.html"
        try:
            if raw_path.exists() and not refresh:
                html = raw_path.read_text(encoding="utf-8", errors="ignore")
            else:
                r = fetch(url)
                r.encoding = "utf-8"
                html = r.text
                snapshot(html, raw_path)
            rec = parse_national(html)
            if not rec:
                log.add("nbs_national", period, url, "PARSE_FAIL", 0)
                continue
            rec.update({"period": period, "source_url": url})
            rows.append(rec)
            log.add("nbs_national", period, url, "OK", 1)
        except Exception as e:  # noqa: BLE001
            log.add("nbs_national", period, url, "FAIL", 0, str(e)[:120])
    df = pd.DataFrame(rows).sort_values("period").reset_index(drop=True)
    front = ["period", "invest_yi", "invest_yoy", "resi_invest_yi", "resi_invest_yoy",
             "new_start_wm", "new_start_yoy", "resi_new_start_wm", "resi_new_start_yoy",
             "completed_wm", "completed_yoy",
             "sales_area_wm", "sales_area_yoy", "resi_sales_area_wm", "resi_sales_area_yoy",
             "sales_amt_yi", "sales_amt_yoy", "resi_sales_amt_yi", "resi_sales_amt_yoy",
             "inventory_wm", "inventory_yoy", "resi_inventory_wm", "resi_inventory_yoy",
             "funding_yi", "funding_yoy", "secondhand_area_wm", "secondhand_area_yoy",
             "central_sales_area_wm", "central_sales_area_yoy", "central_sales_amt_yi", "central_sales_amt_yoy"]
    df = df.reindex(columns=[c for c in front if c in df.columns])
    df.to_csv(PROC / src["parsed_csv"], index=False, encoding="utf-8-sig")
    return df


# =====================================================================
# 3) LPR（中国人民银行）
# =====================================================================
def parse_lpr(html: str):
    txt = clean_text(soup_of(html).get_text())
    m = re.search(r"1年期LPR为([0-9.]+)%.*?5年期以上LPR为([0-9.]+)%", txt)
    if not m:
        return None
    return float(m.group(1)), float(m.group(2))


def collect_lpr(cfg: dict, log: SourceLog, refresh: bool = False) -> pd.DataFrame:
    src = cfg["sources"]["lpr"]
    url = src["column_url"]
    found: dict[str, tuple[str, str]] = {}   # date -> (title, url)
    visited: set[str] = set()
    for page in range(0, int(src.get("max_pages", 6))):
        if url in visited:
            break
        visited.add(url)
        try:
            r = fetch(url)
        except Exception:  # noqa: BLE001
            break
        r.encoding = "utf-8"
        soup = soup_of(r.text)
        for a in soup.find_all("a"):
            t = clean_text(a.get_text())
            m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日.*LPR", t)
            h = a.get("href", "")
            if m and h:
                d = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
                if d not in found:
                    found[d] = (t, urljoin("https://www.pbc.gov.cn", h))
        # 翻页：下一页链接放在 tagname 属性（形如 /zhengcehuobisi/.../de24575c-2.html）
        nxt = None
        for a in soup.find_all("a"):
            if "下一页" in a.get_text():
                nxt = a.get("tagname") or a.get("href")
                break
        if not nxt or nxt.startswith("["):
            break
        if min(found) [:7] < src["since"]:
            break
        url = urljoin("https://www.pbc.gov.cn", nxt)
    rows = []
    for d, (t, url) in sorted(found.items()):
        if d[:7] < src["since"]:
            continue
        raw_path = RAW / "pbc_lpr" / f"{d}.html"
        try:
            if raw_path.exists() and not refresh:
                html = raw_path.read_text(encoding="utf-8", errors="ignore")
            else:
                r = fetch(url)
                r.encoding = "utf-8"
                html = r.text
                snapshot(html, raw_path)
            v = parse_lpr(html)
            if not v:
                log.add("lpr", d[:7], url, "PARSE_FAIL", 0)
                continue
            rows.append({"date": d, "period": d[:7], "lpr_1y": v[0], "lpr_5y": v[1], "source_url": url})
            log.add("lpr", d[:7], url, "OK", 1)
        except Exception as e:  # noqa: BLE001
            log.add("lpr", d[:7], url, "FAIL", 0, str(e)[:120])
    df = pd.DataFrame(rows).drop_duplicates("period", keep="last").sort_values("date").reset_index(drop=True)
    # 补齐 2024-12：若 since 后首条公告晚于 since，向前找一条不早于 since 前 1 个月内的公告即可覆盖
    df.to_csv(PROC / src["parsed_csv"], index=False, encoding="utf-8-sig")
    return df


# =====================================================================
# 4) 武汉市统计公报（年度）
# =====================================================================
def _sign(word: str) -> int:
    return -1 if word == "下降" else 1


def parse_wuhan_bulletin(html: str) -> dict:
    txt = clean_text(soup_of(html).get_text())
    r: dict = {}
    m = re.search(r"地区生产总值（GDP）([\d.]+)亿元.*?比上年增长([\d.]+)%", txt)
    if m:
        r["gdp_yi"], r["gdp_growth_pct"] = float(m.group(1)), float(m.group(2))
    m = re.search(r"常住人口([\d.]+)万人", txt)
    if m:
        r["population_wan"] = float(m.group(1))
    m = re.search(r"城镇化率(?:达到|为)?([\d.]+)%", txt) or re.search(r"常住人口城镇化率）为([\d.]+)%", txt)
    if m:
        r["urbanization_pct"] = float(m.group(1))
    m = re.search(r"居民人均可支配收入([\d.]+)元，比上年增长([\d.]+)%", txt)
    if m:
        r["income_yuan"], r["income_growth_pct"] = float(m.group(1)), float(m.group(2))
    m = re.search(r"房地产开发投资比上年(下降|增长)([\d.]+)%", txt)
    if m:
        r["re_invest_growth_pct"] = _sign(m.group(1)) * float(m.group(2))
    m = re.search(r"住宅开发投资(下降|增长)([\d.]+)%", txt)
    if m:
        r["re_invest_resi_growth_pct"] = _sign(m.group(1)) * float(m.group(2))
    m = re.search(r"新开工面积([\d.]+)万平方米，比上年(增长|下降)([\d.]+)%", txt)
    if m:
        r["new_start_wm"], r["new_start_growth_pct"] = float(m.group(1)), _sign(m.group(2)) * float(m.group(3))
    m = re.search(r"房屋竣工面积([\d.]+)万平方米", txt)
    if m:
        r["completed_wm"] = float(m.group(1))
    m = re.search(r"三次产业结构为([\d.]+)[∶:]([\d.]+)[∶:]([\d.]+)", txt)
    if m:
        r["industry_structure"] = f"{m.group(1)}:{m.group(2)}:{m.group(3)}"
    m = re.search(r"人均地区生产总值([\d.]+)元", txt)
    if m:
        r["gdp_per_capita_yuan"] = float(m.group(1))
    m = re.search(r"一般公共预算收入([\d.]+)亿元", txt)
    if m:
        r["general_budget_revenue_yi"] = float(m.group(1))
    return r


def collect_wuhan_annual(cfg: dict, log: SourceLog, refresh: bool = False) -> pd.DataFrame:
    src = cfg["sources"]["wuhan_annual"]
    list_url = src["list_url"]
    r = fetch(list_url)
    r.encoding = "utf-8"
    soup = soup_of(r.text)
    links: dict[int, str] = {}
    for a in soup.find_all("a"):
        t = clean_text(a.get_text())
        m = re.search(r"(\d{4})年.*统计公报", t)
        h = a.get("href", "")
        if m and h.endswith(".shtml"):
            links.setdefault(int(m.group(1)), urljoin(list_url, h))
    rows = []
    for year in sorted(links):
        if year < int(src.get("since_year", 2022)):
            continue
        url = links[year]
        raw_path = RAW / "wuhan_bulletin" / f"{year}.html"
        try:
            if raw_path.exists() and not refresh:
                html = raw_path.read_text(encoding="utf-8", errors="ignore")
            else:
                rr = fetch(url)
                rr.encoding = "utf-8"
                html = rr.text
                snapshot(html, raw_path)
            rec = parse_wuhan_bulletin(html)
            if not rec:
                log.add("wuhan_annual", str(year), url, "PARSE_FAIL", 0)
                continue
            rec.update({"year": year, "source_url": url})
            rows.append(rec)
            log.add("wuhan_annual", str(year), url, "OK", 1)
        except Exception as e:  # noqa: BLE001
            log.add("wuhan_annual", str(year), url, "FAIL", 0, str(e)[:120])
    df = pd.DataFrame(rows).sort_values("year").reset_index(drop=True)
    front = ["year", "gdp_yi", "gdp_growth_pct", "gdp_per_capita_yuan", "population_wan", "urbanization_pct",
             "income_yuan", "income_growth_pct", "re_invest_growth_pct", "re_invest_resi_growth_pct",
             "new_start_wm", "new_start_growth_pct", "completed_wm", "industry_structure",
             "general_budget_revenue_yi", "source_url"]
    df = df.reindex(columns=[c for c in front if c in df.columns])
    df.to_csv(PROC / src["parsed_csv"], index=False, encoding="utf-8-sig")
    return df


# =====================================================================
def main():
    ap = argparse.ArgumentParser(description="采集宏观数据（70城房价指数 / 全国房地产 / LPR / 武汉统计公报）")
    ap.add_argument("--config", default=None)
    ap.add_argument("--only", default="all", choices=["all", "70city", "national", "lpr", "annual"])
    ap.add_argument("--refresh", action="store_true")
    args = ap.parse_args()

    cfg = load_sources(args.config)
    PROC.mkdir(parents=True, exist_ok=True)
    log = SourceLog()

    if args.only in ("all", "70city"):
        d = collect_70city(cfg, log, args.refresh)
        print(f"[70city] {len(d)} 期 -> {d['period'].min()} ~ {d['period'].max()}")
        print(d.tail(3).to_string())
    if args.only in ("all", "national"):
        d = collect_national(cfg, log, args.refresh)
        print(f"[national] {len(d)} 期 -> {d['period'].min()} ~ {d['period'].max()}")
        print(d.tail(2).to_string())
    if args.only in ("all", "lpr"):
        d = collect_lpr(cfg, log, args.refresh)
        print(f"[lpr] {len(d)} 条 -> {d['date'].min()} ~ {d['date'].max()}")
        print(d.to_string())
    if args.only in ("all", "annual"):
        d = collect_wuhan_annual(cfg, log, args.refresh)
        print(f"[annual] {len(d)} 年")
        print(d.to_string())


if __name__ == "__main__":
    main()