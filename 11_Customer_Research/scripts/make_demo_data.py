# -*- coding: utf-8 -*-
"""
生成【模拟演示数据】survey_responses_demo.csv（n=120，随机种子 20261223）。

⚠️ 重要声明
- 本脚本生成的每一行都是电脑随机模拟的，不是真实调查结果，不可用于引用、汇报或正式结论。
- 它的唯一用途：在还没有真实问卷回收数据时，演示 `analyze_survey.py` 的分析口径、图表与报告结构。
- 拿到真实问卷数据后，把导出表按 `config/编码手册.md` 重命名列（is_demo=0），保存为
  `data/survey_responses.csv`，再运行 `python scripts/analyze_survey.py --input data/survey_responses.csv` 即可。
"""
from pathlib import Path
import numpy as np
import pandas as pd

SEED = 20261223
N = 120
rng = np.random.default_rng(SEED)
HERE = Path(__file__).resolve().parents[1]
OUT = HERE / "data" / "survey_responses_demo.csv"

AREAS = ["100-125", "126-143", "144-160", "161-180", "181-220", "220以上"]
AREA_MID = {"100-125": 112.5, "126-143": 134.5, "144-160": 152.0, "161-180": 170.5, "181-220": 200.5, "220以上": 240.0}
BUYER_TYPES = ["首次改善", "再次改善", "首次置业", "为子女父母", "投资保值"]
BT_P = [0.42, 0.28, 0.16, 0.08, 0.06]

OCC = ["IT互联网", "金融", "教育科研", "体制内", "医疗", "企业管理", "个体自由", "制造业", "其他"]
OCC_P = [0.28, 0.10, 0.10, 0.10, 0.06, 0.10, 0.08, 0.10, 0.08]

AGES = ["25以下", "25-30", "31-35", "36-40", "41-45", "46-50", "51以上"]

FAM = ["单身", "新婚无孩", "一孩", "二孩及以上", "三代同堂"]
FAM_P = [0.13, 0.15, 0.40, 0.20, 0.12]

HOME = ["东湖高新区", "武昌区", "洪山区", "江夏区", "江汉区", "江岸区", "汉阳区", "其他"]
HOME_P = [0.32, 0.14, 0.14, 0.12, 0.08, 0.06, 0.08, 0.06]
WORK = ["光谷中心城", "光谷其他", "武昌洪山", "汉口", "汉阳", "其他"]
WORK_P = [0.30, 0.20, 0.20, 0.12, 0.08, 0.10]

PURPOSE = ["自住改善", "子女教育", "结婚", "养老", "资产保值", "其他"]
PURPOSE_P = [0.60, 0.14, 0.10, 0.06, 0.08, 0.02]
ROOM = ["3室2厅2卫", "4室2厅2卫", "4室2厅3卫", "5室及以上"]
ROOM_P = [0.25, 0.45, 0.20, 0.10]
PROD = ["小高层洋房", "高层", "叠拼", "大平层", "均可看总价品质"]
PROD_P = [0.45, 0.25, 0.12, 0.10, 0.08]
DELIV = ["已现房", "1年内", "1-2年", "2-3年", "3年以上"]
DELIV_P = [0.30, 0.20, 0.30, 0.15, 0.05]

IMP = {"price": 4.6, "efficiency": 4.4, "property": 4.2, "landscape": 3.8, "lowdensity": 3.9, "school": 3.8,
       "metro": 3.9, "amenity": 3.7, "layout": 4.5, "fitout": 3.9, "brand": 3.9, "neighbour": 3.2}

COMPS = ["香港置地·元庐", "中建壹品·汉韵公馆", "光谷·鼎正悦府", "光谷交通招商·天青府", "深业·翠微谷",
         "中粮·光谷祥云", "中建壹品·光谷元著", "城投南山长投·领峯"]
COMP_W = [0.30, 0.25, 0.22, 0.18, 0.22, 0.10, 0.16, 0.10]

SWITCH = ["价格更低", "位置通勤", "学区", "品牌", "户型产品", "现房交付", "物业社区", "其他"]
SWITCH_P = [0.26, 0.16, 0.10, 0.10, 0.16, 0.08, 0.08, 0.06]
BLOCK = ["总价超预算", "首付月供压力", "担心交付", "想等降价", "学区不确定", "户型面积不合适", "物业费装修", "其他"]
BLOCK_P = [0.30, 0.16, 0.12, 0.18, 0.08, 0.06, 0.06, 0.04]

COMMENTS_OK = [
    "希望总价能控制在 300 万左右，超了压力大", "更看重物业和小区环境，不想要太密的高层",
    "担心期房交付，最好现房或准现房", "学区不确定，销售也说不清楚", "143 平四房够用，得房率高一点就值",
    "单价可以接受但总价太高，首付还差一点", "看了元庐和汉韵公馆，还在比较", "等等看年底有没有优惠",
    "洋房住起来舒服，但总价差不多宁愿面积大一点", "", "", "", "",
]

rows = []
for i in range(N):
    bt = rng.choice(BUYER_TYPES, p=BT_P)
    # 年龄
    if bt == "首次置业":
        age = rng.choice(AGES[:4], p=[0.12, 0.40, 0.30, 0.18])
    elif bt == "投资保值":
        age = rng.choice(AGES[2:], p=[0.20, 0.30, 0.28, 0.14, 0.08])
    else:
        age = rng.choice(AGES[1:], p=[0.12, 0.26, 0.27, 0.18, 0.11, 0.06])
    occ = rng.choice(OCC, p=OCC_P)
    fam = rng.choice(FAM, p=FAM_P)
    inc = float(rng.choice([10, 27.5, 42.5, 65, 100, 150], p=[0.04, 0.18, 0.28, 0.28, 0.15, 0.07]))
    home = rng.choice(HOME, p=HOME_P)
    work = rng.choice(WORK, p=WORK_P)
    commute = int(np.clip(rng.normal(28, 12), 5, 75))
    # 预算
    mu = {"首次置业": 205, "首次改善": 305, "再次改善": 425, "为子女父母": 330, "投资保值": 340}[bt]
    budget = float(np.clip(rng.normal(mu, mu * 0.19), 120, 800))
    budget = round(budget / 5) * 5
    dp = float(rng.choice([20, 25, 35, 45, 55], p=[0.10, 0.30, 0.32, 0.18, 0.10]))
    purpose = rng.choice(PURPOSE, p=PURPOSE_P)
    # 面积偏好
    if bt == "首次置业":
        area_p = [0.14, 0.42, 0.24, 0.14, 0.04, 0.02]
    elif bt in ("首次改善", "再次改善"):
        area_p = [0.03, 0.27, 0.35, 0.22, 0.09, 0.04]
    else:
        area_p = [0.06, 0.28, 0.34, 0.20, 0.08, 0.04]
    area = str(rng.choice(AREAS, p=area_p))
    cur_area = float(np.clip(rng.normal({"首次置业": 72, "首次改善": 92, "再次改善": 118, "为子女父母": 96, "投资保值": 95}[bt], 18), 35, 220))
    cur_area = round(cur_area)
    room = str(rng.choice(ROOM, p=ROOM_P))
    prod = str(rng.choice(PROD, p=PROD_P))
    deliv = str(rng.choice(DELIV, p=DELIV_P))
    imps = {k: int(np.clip(round(rng.normal(v, 0.75)), 1, 5)) for k, v in IMP.items()}
    top_pool = sorted(imps.items(), key=lambda kv: (-kv[1], kv[0]))[:3]
    top3 = top_pool[int(rng.integers(0, len(top_pool)))][0]
    # PSM（约 4% 故意制造逻辑跳档，用来演示清洗规则）；标准差设得较宽，使四条心理价位曲线有足够重叠
    tc = int(np.clip(rng.normal(16500, 4200), 9000, 24000))
    ch = int(np.clip(rng.normal(19300, 3200), 12000, 26000))
    ex = int(np.clip(rng.normal(23600, 2900), 17000, 29000))
    te = int(np.clip(rng.normal(26800, 3400), 20000, 35000))
    ch = max(ch, tc + 1500)
    ex = max(ex, ch + 1500)
    te = max(te, ex + 1500)
    tc, ch, ex, te = int(tc), int(ch), int(ex), int(te)
    if rng.random() < 0.04:      # 4% 逻辑不一致（例：把“太贵”填得比“有点贵”低）
        te, ex = ex, te
    # 同总价选择（与低密重要性相关）
    p_low = 0.42 + 0.08 * (imps["lowdensity"] - 3.5)
    u = rng.random()
    if u < max(0.15, p_low):
        choice = "143㎡低密洋房"
    elif u < 0.76:
        choice = "168㎡高层大平层"
    else:
        choice = "说不清"
    wtp = float(np.clip(rng.normal(8.5 + 1.8 * (imps["lowdensity"] - 3.5) + 0.5 * (imps["property"] - 4), 3.8), 0, 30))
    # 竞品
    seen = []
    for c, w in zip(COMPS, COMP_W):
        if rng.random() < w:
            seen.append(c)
    if not seen and rng.random() > 0.35:
        seen = [str(rng.choice(COMPS, p=np.array(COMP_W) / sum(COMP_W)))]
    competitors = ";".join(seen) if seen else "无"
    rows.append({
        "respondent_id": f"R{i + 1:03d}", "is_demo": 1,
        "submitted_date": f"2026-12-{int(rng.integers(1, 21)):02d}",
        "buyer_type": bt, "age_group": age, "occupation": occ, "family_stage": fam,
        "income_wan": inc, "home_district": home, "current_area_sqm": cur_area,
        "work_place": work, "commute_min": commute, "budget_wan": budget,
        "down_payment_pct": dp, "purpose": purpose, "target_area": area,
        "target_area_mid": AREA_MID[area], "room_type": room, "product_pref": prod,
        "delivery_tolerance": deliv,
        **{f"imp_{k}": v for k, v in imps.items()},
        "top3_first": top3,
        "psm_too_cheap": tc, "psm_cheap": ch, "psm_expensive": ex, "psm_too_expensive": te,
        "choice_same_total": choice, "wtp_premium_pct": round(wtp, 1),
        "competitors_seen": competitors, "switch_reason": str(rng.choice(SWITCH, p=SWITCH_P)),
        "blocker": str(rng.choice(BLOCK, p=BLOCK_P)),
        "nps": int(np.clip(round(rng.normal(6.8, 1.7)), 0, 10)),
        "comment": str(rng.choice(COMMENTS_OK)),
    })

df = pd.DataFrame(rows)
OUT.parent.mkdir(parents=True, exist_ok=True)
df.to_csv(OUT, index=False, encoding="utf-8-sig")
print(f"saved DEMO data: {OUT} rows={len(df)} cols={df.shape[1]} (is_demo=1，仅用于演示方法，非真实调查结果)")