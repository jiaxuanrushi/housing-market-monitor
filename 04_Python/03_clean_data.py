# -*- coding: utf-8 -*-
"""
03_clean_data.py
数据清洗与标准化：
  1) 住宅成交：拆分 区域明细表 housing_monthly 与 全市合计表 city_monthly_total；
  2) 土地成交：以官方「成交信息表」（2025年第1号—2026年第16号）为主表，
     以中国土地市场网「成交公示」+ 官方报道 补录 2026-09-12 至 2026-11-30 的成交地块（supplement）；
     统一地块编号、日期、用途分类、区域、集团归属，程序复算楼面价、溢价率、容积率。

输出（02_Clean_Data/）：
  housing_monthly.csv、city_monthly_total.csv、land_transactions.csv、land_missing.csv
"""
import re
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "01_Raw_Data"
CLEAN = ROOT / "02_Clean_Data"
CLEAN.mkdir(parents=True, exist_ok=True)

DISTRICT_ORDER = ["江岸区", "江汉区", "硚口区", "汉阳区", "青山区", "武昌区", "洪山区", "东西湖区",
                  "东湖高新区", "经济开发区", "长江新区", "江夏区", "黄陂区", "蔡甸区", "新洲区", "汉南区"]

# 区域识别：按关键词匹配（注意先匹配“东湖新技术开发区/武汉经济技术开发区”等长词）
DISTRICT_RULES = [
    ("东湖新技术开发区", "东湖高新区"), ("东湖高新区", "东湖高新区"), ("东湖新技术", "东湖高新区"),
    ("武汉经济技术开发区", "经济开发区"), ("经开区", "经济开发区"), ("经济开发区", "经济开发区"),
    ("长江新区", "长江新区"), ("东西湖区", "东西湖区"), ("江岸区", "江岸区"), ("江汉区", "江汉区"),
    ("硚口区", "硚口区"), ("汉阳区", "汉阳区"), ("武昌区", "武昌区"), ("青山区", "青山区"),
    ("洪山区", "洪山区"), ("江夏区", "江夏区"), ("黄陂区", "黄陂区"), ("蔡甸区", "蔡甸区"),
    ("新洲区", "新洲区"), ("汉南区", "汉南区"),
]

# 集团归属规则（关键词 -> 集团/品牌简称）；未知的记为“其他”
GROUP_RULES = [
    ("武汉城建瑞臻", "武汉城建集团"), ("武汉城建", "武汉城建集团"), ("武汉城投置业", "武汉城投集团"),
    ("湖北天创", "湖北天创"),
    ("武汉林海", "保利发展"), ("湖北保利", "保利发展"), ("保利", "保利发展"),
    ("武汉致徽", "绿城中国"), ("绿城", "绿城中国"),
    ("武汉兆悦茂", "建发·金茂（联合体）"),
    ("华润置地", "华润置地"),
    ("武汉招商", "招商蛇口"), ("武汉招城", "招商蛇口"), ("招阳置业", "招商蛇口"), ("招盈置业", "招商蛇口"),
    ("中建", "中国建筑"), ("中海", "中海地产"), ("万科", "万科"), ("龙湖", "龙湖集团"), ("金地", "金地集团"),
    ("武汉复智", "复地"), ("武汉复腾", "复地"),
    ("五八农场", "湖北省五八农场"),
    ("江夏城市更新", "江夏城更集团"), ("江夏区城更", "江夏城更集团"), ("江夏城更", "江夏城更集团"),
    ("江夏金裕", "江夏城更集团"), ("江夏金泽", "江夏城更集团"), ("江夏丰景和", "江夏城更集团"),
    ("江夏兴宸安", "江夏城更集团"), ("江夏嘉景和", "江夏城更集团"),
    ("经开新程", "经开新程（车谷平台）"),
    ("武汉光谷地产", "光谷地产"), ("光谷科学岛", "光谷科学岛"), ("光谷宜居", "光谷宜居"),
    ("武汉光谷城市开发", "光谷城开"),
    ("洪投", "洪山城投"), ("临空港", "临空港（东西湖）平台"), ("长江新区", "长江新区平台"),
    ("汉阳城市更新", "汉阳城更"), ("青山古镇城市更新", "青山城更"),
    ("汉成盛泽", "汉成置业"), ("汉成", "汉成置业"),
    ("清能", "湖北清能"), ("武汉鼎源", "鼎源地产"),
    ("武汉地产控股", "武汉地产集团"), ("邦成宏泰", "邦成宏泰"), ("湖北省建工", "湖北建工"),
    ("湖北联投", "湖北联投"), ("联投", "湖北联投"),
]


def map_district(location: str) -> str:
    loc = str(location or "")
    for kw, d in DISTRICT_RULES:
        if kw in loc:
            return d
    return "未识别"


def classify_use(use: str) -> str:
    u = str(use or "")
    if not any(k in u for k in ["住宅", "居住", "商住"]):
        return "非住宅"
    if "商住" in u:
        return "住宅兼商业"
    comm_kw = ["商业", "商服", "商务金融", "零售商业", "餐饮", "旅馆", "商务"]
    if any(k in u for k in comm_kw):
        return "住宅兼商业"
    tokens = [t for t in re.split(r"[、，,;；]", u) if t.strip()]
    anc_kw = ["住宅", "居住", "绿地", "公园"]
    non_anc = [t for t in tokens if not any(k in t for k in anc_kw)]
    if not non_anc:
        return "纯住宅"
    return "其他含住宅的综合"


def map_group(dev: str) -> str:
    d = str(dev or "")
    for kw, g in GROUP_RULES:
        if kw in d:
            return g
    return "其他"


def norm_land_id(s: str) -> str:
    s = str(s or "").strip().replace("（", "(").replace("）", ")").replace("〔", "(").replace("〕", ")")
    s = s.replace(" ", "")
    return s


def parse_gfa(s):
    """解析规划建筑面积文本。返回 (数值, 说明)。"""
    if pd.isna(s):
        return None, "缺失"
    t = str(s).replace(",", "").strip()
    nums = re.findall(r"\d+(?:\.\d+)?", t)
    if not nums:
        return None, "无法解析"
    note = ""
    if "-" in t and len(nums) >= 2:
        v = (float(nums[0]) + float(nums[1])) / 2
        note = f"原文为区间“{t}”，取中值"
    else:
        v = float(nums[0])
        if re.search(r"[（(]", t):
            note = f"原文“{t}”，取括号前主数值"
    return v, note


# ----------------------------------------------------------------------------
# 1. 住宅成交
# ----------------------------------------------------------------------------
def clean_housing():
    raw = pd.read_csv(RAW / "housing_parsed_raw.csv", dtype={"month": str})
    raw["district"] = raw["district"].astype(str).str.strip()

    district = raw[raw["is_total"] == 0].copy()
    city = raw[raw["is_total"] == 1].copy()

    num_cols = ["housing_units", "housing_area", "office_units", "office_area", "commercial_units",
                "commercial_area", "other_units", "other_area", "total_units", "total_area"]
    for c in num_cols:
        district[c] = pd.to_numeric(district[c], errors="coerce")
        city[c] = pd.to_numeric(city[c], errors="coerce")
    for c in ["housing_units", "office_units", "commercial_units", "other_units", "total_units"]:
        district[c] = district[c].astype("Int64")
        city[c] = city[c].astype("Int64")

    district["_ord"] = district["district"].map({d: i for i, d in enumerate(DISTRICT_ORDER)}).fillna(99)
    district = district.sort_values(["month", "_ord"]).drop(columns="_ord")
    district = district.rename(columns={"month": "month", "district": "district"})
    district = district[["month", "district", "housing_units", "housing_area", "office_units", "office_area",
                         "commercial_units", "commercial_area", "other_units", "other_area",
                         "total_units", "total_area", "source_url", "publish_date"]]
    district.to_csv(CLEAN / "housing_monthly.csv", index=False, encoding="utf-8-sig")

    city = city[["month", "housing_units", "housing_area", "office_units", "office_area",
                 "commercial_units", "commercial_area", "other_units", "other_area",
                 "total_units", "total_area", "source_url", "publish_date"]].sort_values("month")
    city.to_csv(CLEAN / "city_monthly_total.csv", index=False, encoding="utf-8-sig")
    print(f"[housing] 区域明细 {len(district)} 行（{district.month.nunique()}个月 × 各区域），全市合计 {len(city)} 行")
    return district, city


# ----------------------------------------------------------------------------
# 2. 土地成交
# ----------------------------------------------------------------------------
def clean_land_core():
    raw = pd.read_csv(RAW / "land_parsed_raw.csv", dtype=str)
    raw = raw[raw["land_use_raw"].notna() & raw["land_id_raw"].notna()].copy()
    raw["transaction_date"] = pd.to_datetime(raw["transaction_date_raw"].str.replace(".", "-", regex=False),
                                             format="mixed", errors="coerce")
    # 日期缺失的原始记录保留（列入缺失清单）；有日期但不在统计区间内的剔除
    in_range = raw["transaction_date"].isna() | ((raw["transaction_date"] >= "2025-01-01") & (raw["transaction_date"] <= "2026-11-30"))
    raw = raw[in_range].copy()

    out = pd.DataFrame()
    out["land_id"] = raw["land_id_raw"].map(norm_land_id)
    out["transaction_date"] = raw["transaction_date"].dt.strftime("%Y-%m-%d").fillna("")
    out["location"] = raw["location"].str.strip()
    out["district"] = out["location"].map(map_district)
    out["land_use"] = raw["land_use_raw"].str.strip()
    out["land_use_category"] = out["land_use"].map(classify_use)
    out["is_residential"] = (out["land_use_category"] != "非住宅").astype(int)
    out["land_area"] = pd.to_numeric(raw["land_area_raw"], errors="coerce")
    gfa_parsed = raw["planned_gfa_raw"].map(parse_gfa)
    out["planned_gfa"] = [x[0] for x in gfa_parsed]
    out["gfa_note"] = [x[1] for x in gfa_parsed]
    out["starting_price"] = pd.to_numeric(raw["starting_price_raw"], errors="coerce")
    out["transaction_price"] = pd.to_numeric(raw["transaction_price_raw"], errors="coerce")
    out["developer"] = raw["developer_raw"].str.strip()
    out["developer_group"] = out["developer"].map(map_group)
    out["bidder_count"] = pd.NA
    out["bidding_rounds"] = pd.NA
    out["announcement"] = raw["announcement"]
    out["source_type"] = "官方成交信息表"
    out["source_url"] = raw["source_url"]
    out["publish_date"] = raw["publish_date"].str[:10]
    out["notes"] = out["gfa_note"].replace("", pd.NA)
    # 官方表成交时间空缺的记录
    nodate = out["transaction_date"] == ""
    if nodate.any():
        out.loc[nodate, "notes"] = (out.loc[nodate, "notes"].fillna("") + "；官方成交信息表成交时间空缺").str.strip("；")
    return out


def clean_land_supplement():
    """补录 2026-09-12 至 2026-11-30 成交地块（中国土地市场网成交公示 + 官方报道）。"""
    sup = pd.read_csv(RAW / "land_supplement_parsed.csv", dtype=str)
    out = pd.DataFrame()
    out["land_id"] = sup["land_id_raw"].map(norm_land_id)
    out["transaction_date"] = sup["transaction_date"]
    out["location"] = sup["location"].str.replace(r"[（(][^（）()]*项目[^（）()]*[）)]$", "", regex=True).str.strip()
    out["district"] = sup["location"].map(map_district)
    out["land_use"] = sup["land_use"].map(lambda s: "住宅" if "普通商品住房" in str(s) else str(s))
    out["land_use_category"] = out["land_use"].map(classify_use)
    out["is_residential"] = (out["land_use_category"] != "非住宅").astype(int)
    out["land_area"] = pd.to_numeric(sup["area_ha"].str.extract(r"([\d\.]+)")[0], errors="coerce") * 10000
    out["planned_gfa"] = float("nan")
    out["gfa_note"] = ""
    out["starting_price"] = float("nan")
    out["transaction_price"] = pd.to_numeric(sup["price_wan"].str.extract(r"([\d\.]+)")[0], errors="coerce")
    out["developer"] = sup["developer"].str.strip()
    out["developer_group"] = out["developer"].map(map_group)
    out["bidder_count"] = pd.NA
    out["bidding_rounds"] = pd.NA
    out["announcement"] = sup["announcement"]
    out["source_type"] = "中国土地市场网成交公示"
    out["source_url"] = "https://landchina.mnr.gov.cn/land/cjgs/pmcr/"
    out["publish_date"] = sup["transaction_date"]
    out["notes"] = "官方成交信息表尚未发布，以成交公示补录；规划建面与起始价暂缺"

    # ---- 公开报道可核实的补充字段（仅在有明确公开来源时填写） ----
    # key: land_id -> dict(planned_gfa, starting_price, bidder_count, bidding_rounds, note)
    KNOWN = {
        "P(2026)091号": dict(planned_gfa=67140, starting_price=44060, bidder_count=7, bidding_rounds=66,
                            note="官方报道：7家企业、66轮竞价、溢价33.14%；中指研究院：规划建面67140㎡、起始价44060万元"),
        "P(2026)092号": dict(planned_gfa=93400, starting_price=49620, note="中指研究院：规划建面93400㎡、起始价49620万元、底价成交"),
        "P(2026)093号": dict(planned_gfa=81000, starting_price=43070, note="中指研究院：规划建面81000㎡、起始价43070万元、底价成交"),
        "P(2026)133号": dict(planned_gfa=90000, starting_price=91540, bidder_count=9, bidding_rounds=114,
                            note="中指研究院/公开报道：9家企业、114轮竞价、溢价62.27%；规划建面90000㎡、起始价91540万元"),
        "P(2026)132号": dict(planned_gfa=73610, starting_price=48510, bidder_count=3, bidding_rounds=30,
                            note="官方报道：3家企业、30轮竞价、溢价12.37%；规划建面73610㎡、起始价48510万元"),
    }
    for lid, kv in KNOWN.items():
        m = out["land_id"] == lid
        if m.any():
            for k in ["planned_gfa", "starting_price", "bidder_count", "bidding_rounds"]:
                if k in kv:
                    out.loc[m, k] = kv[k]
            out.loc[m, "notes"] = kv["note"]
            out.loc[m, "source_type"] = "中国土地市场网成交公示+官方报道/中指研究院"

    # 11/13、11/24 两场：公开报道明确“除1宗溢价外其余均底价成交”，故底价地块起始价=成交价
    mask_base = out["starting_price"].isna() & out["land_id"].isin(
        sup.loc[sup["transaction_date"].isin(["2026-11-13", "2026-11-24"]), "land_id_raw"].map(norm_land_id))
    out.loc[mask_base, "starting_price"] = out.loc[mask_base, "transaction_price"]
    out.loc[mask_base, "notes"] = out.loc[mask_base, "notes"].fillna("") + "；公开报道：本场除1宗溢价外均为底价成交"

    # 2026-09-11 第17次出让中唯一溢价地块 P(2026)078号（保利发展），公开报道有完整数据
    rec078 = {
        "land_id": "P(2026)078号", "transaction_date": "2026-09-11", "location": "洪山区白沙一路以北、烽胜路以西",
        "district": "洪山区", "land_use": "住宅、教育", "land_use_category": "其他含住宅的综合", "is_residential": 1,
        "land_area": 72611.66, "planned_gfa": 145223.32, "gfa_note": "含幼儿园2193㎡，公开报道为145223.32㎡",
        "starting_price": 78200, "transaction_price": 89200, "developer": "武汉林海房地产开发有限公司",
        "developer_group": "保利发展", "bidder_count": 2, "bidding_rounds": 22, "announcement": "2026年第17次出让",
        "source_type": "官方报道（武汉市人民政府/公开报道）",
        "source_url": "https://www.wuhan.gov.cn/sy/whyw/202609/t20260914_2847047.shtml",
        "publish_date": "2026-09-14",
        "notes": "8·28新政后首场土拍唯一溢价地块；竞价22轮；溢价14.07%；起始价7.82亿元、成交8.92亿元、楼面价6142元/㎡",
    }
    out = pd.concat([out, pd.DataFrame([rec078])], ignore_index=True)
    return out


def main():
    clean_housing()
    core = clean_land_core()
    sup = clean_land_supplement()
    land = pd.concat([core, sup], ignore_index=True)

    # 去重（同一地块编号若两地出现，保留官方成交信息表）
    land["_prio"] = (land["source_type"] != "官方成交信息表").astype(int)
    land = land.sort_values(["land_id", "_prio"]).drop_duplicates("land_id", keep="first").drop(columns="_prio")

    # 官方成交信息表中 P(2026)078号 的竞价信息由官方报道补充（2家房企、22轮）
    m078 = land["land_id"] == "P(2026)078号"
    if m078.any():
        land.loc[m078, "bidder_count"] = 2
        land.loc[m078, "bidding_rounds"] = 22
        land.loc[m078, "notes"] = (land.loc[m078, "notes"].fillna("") + "；官方报道：2家房企、22轮竞价、溢价14.07%").str.strip("；")

    # 数值列统一
    for c in ["land_area", "planned_gfa", "starting_price", "transaction_price"]:
        land[c] = pd.to_numeric(land[c], errors="coerce").round(2)
    land["far"] = (land["planned_gfa"] / land["land_area"]).round(2)
    land["floor_price"] = (land["transaction_price"] * 10000 / land["planned_gfa"]).round(2)
    land["premium_rate"] = ((land["transaction_price"] - land["starting_price"]) / land["starting_price"] * 100).round(2)

    land["transaction_year"] = land["transaction_date"].str[:4].replace("", "未知")
    land["transaction_month"] = land["transaction_date"].str[:7].replace("", "未知")
    land = land.sort_values(["transaction_date", "land_id"]).reset_index(drop=True)

    cols = ["land_id", "transaction_date", "transaction_year", "transaction_month", "district", "location",
            "land_use", "land_use_category", "is_residential", "land_area", "planned_gfa", "far",
            "starting_price", "transaction_price", "floor_price", "premium_rate", "developer",
            "developer_group", "bidder_count", "bidding_rounds", "announcement", "source_type",
            "source_url", "publish_date", "notes", "gfa_note"]
    land = land[cols]
    land.to_csv(CLEAN / "land_transactions.csv", index=False, encoding="utf-8-sig")

    # 缺失清单：字段缺失情况
    miss = []
    for _, r in land.iterrows():
        gaps = []
        if pd.isna(r["planned_gfa"]):
            gaps.append("规划建筑面积")
        if pd.isna(r["starting_price"]):
            gaps.append("起始价")
        if pd.isna(r["floor_price"]):
            gaps.append("楼面价(由规划建面计算)")
        if pd.isna(r["premium_rate"]):
            gaps.append("溢价率(由起始价计算)")
        if pd.isna(r["bidder_count"]):
            gaps.append("竞买企业数")
        if pd.isna(r["bidding_rounds"]):
            gaps.append("竞价轮次")
        if gaps:
            miss.append({"land_id": r["land_id"], "transaction_date": r["transaction_date"], "district": r["district"],
                         "land_use": r["land_use"], "source_type": r["source_type"], "missing_fields": "、".join(gaps)})
    miss_df = pd.DataFrame(miss)
    miss_df.to_csv(CLEAN / "land_missing.csv", index=False, encoding="utf-8-sig")

    # 未补录清单（官方成交信息表 2026-09-15 后未再更新）
    other_missing = pd.DataFrame([
        {"区间": "2026-09-12 至 2026-11-30", "说明": "官方“成交结果—成交信息表”栏目停留在2026年第16号（2026-09-15发布，覆盖至2026-09-11成交），此后三场含住宅用地出让（2026-10-16、2026-11-13、2026-11-24，共34宗）已依据中国土地市场网成交公示补录；其中19宗底价普通商品住房用地的规划建面、容积率无公开逐宗数据，已在 land_missing.csv 列明", "来源": "武汉市自然资源和城乡建设局 成交结果栏目；中国土地市场网 成交公示"},
        {"区间": "2026-09-12 至 2026-11-30（非住宅小地块）", "说明": "上述三场以外、期间可能零星成交的工业/商业小地块未逐宗检索补录（不影响住宅用地口径统计）", "来源": "—"},
        {"区间": "2025年第3号、2026年第4号公告", "说明": "成交结果栏目中未检索到对应公告的成交信息表（可能为空号或未公开），已在数据来源清单留档", "来源": "成交结果栏目列表页"},
    ])
    other_missing.to_csv(CLEAN / "land_missing_unrecorded.csv", index=False, encoding="utf-8-sig")

    print(f"[land] 总记录 {len(land)} 条；住宅类 {int(land.is_residential.sum())} 条；"
          f"官方成交信息表 {int((land.source_type == '官方成交信息表').sum())} 条；补录 {int((land.source_type != '官方成交信息表').sum())} 条")
    print(land.groupby("land_use_category").size().to_string())
    print("日期范围：", land.transaction_date.min(), "~", land.transaction_date.max())
    print("缺失字段记录数：", len(miss_df), "-> land_missing.csv")
    return land


if __name__ == "__main__":
    main()