# 10_City_Monitor ｜ 武汉楼市行情监测体系（可迁移）

> 把「单地块研究（091 号）」升级为**城市级、配置驱动、可每月更新**的房地产行情监测体系：
> 数据层 → 指标层 → 模型层 → 报告层，城市与地块都是配置参数。

## 一、这套东西能产出什么

| 产品 | 文件 | 说明 |
|---|---|---|
| **月度看板**（一页） | `08_Report/武汉楼市月度监测看板_2026-11.html` | 10 个 KPI + 6 张图，单文件、图片内嵌，可直接发送/打印 |
| **季度研判**（18 页） | `08_Report/武汉房地产市场季度研判_2026Q4.pptx` / `.pdf` | 宏观 → 政策 → 供需 → 价格 → 区域评分卡 → 土地 → 情景 → 拿地机会 |
| **地块测算模板**（批量） | `output/拿地比选表.xlsx` / `.csv` / `.md` | 一块地一个 YAML，同一引擎批量比选（091 / 132 / 133 / 063）；`opportunity_map.png` 为 16 区拿地机会地图 |
| 数据质量报告 | `output/数据质量检查报告.md` | 数据契约 107 项自动校验（PASS 105 / WARN 2 / FAIL 0） |
| 宏观联动分析 | `output/宏观联动分析.md` | 事件研究、相关/滞后、OLS 弹性、2027 情景传导 |

## 二、目录结构（四层）

```
10_City_Monitor/
├── config/                     ← 配置层：换城市/换地块只改这里
│   ├── sources.yaml            # 城市与数据源（URL 模板、抓取参数、起止时间）
│   ├── dim_region.csv          # 区域维度表（16区 + 别名：光谷=东湖高新区…）
│   ├── indicators.yaml         # 指标口径字典（写入 dim_metric）
│   ├── dq_rules.yaml           # 数据契约（主键/非空/值域/覆盖/合计核对/异常阈值）
│   ├── policy_events.csv       # 政策与重大事件时间轴（附来源链接）
│   └── projects/*.yaml         # 地块参数卡（091 / 132 / 133 / 063）
├── etl/                        ← 采集层
│   ├── common.py               # HTTP 重试、快照、采集日志
│   ├── collect_macro.py        # 70城房价指数 / 全国房地产 / LPR / 武汉统计公报
│   └── collect_housing_update.py  # 住宅月报「增量发现」：官方栏目页出现新月份 → 抓取+解析
├── warehouse/                  ← 数仓层（SQLite：data/wuhan_market.db）
│   ├── schema.sql              # dim_region / dim_metric / dim_source / fact_metrics / 视图
│   ├── build_warehouse.py      # 把 成交+土地+宏观+事件 装进同一库
│   └── dq_check.py             # 读 dq_rules.yaml 执行数据契约校验
├── analysis/                   ← 指标层
│   ├── indicators.py           # 全市/分区月度指标 → CSV + 长表 fact_metrics
│   ├── scorecard.py            # 16区健康度评分卡（6维度百分位加权 → 红黄绿灯）
│   └── macro_link.py           # 事件研究 / 相关滞后 / OLS 弹性 / 情景传导
├── models/                     ← 模型层
│   ├── plot_engine.py          # 参数化地块测算引擎（与 06_Financial_Model 同口径）
│   └── compare_plots.py        # 批量比选 → 拿地比选表 + 对比图 + 机会地图
├── reporting/                  ← 报告层
│   ├── theme.py / charts_lib.py    # 统一视觉与 11 张图表
│   ├── build_dashboard.py          # 月度看板 HTML
│   └── build_quarter_ppt.py        # 季度研判 PPT + PDF
├── data/
│   ├── raw/                    # 原始页快照（nbs_70city / nbs_national / pbc_lpr / wuhan_bulletin）
│   ├── processed/              # 清洗后的宏观与指标 CSV
│   └── wuhan_market.db         # 城市行情数仓（fact_metrics 3,700+ 行）
├── output/                     # 比选表、图表、DQ 报告、宏观联动 md
└── run_all.py                  # 一键运行
```

## 三、怎么跑

```bash
cd 10_City_Monitor
python run_all.py            # 离线全流程（数仓→指标→评分卡→宏观→DQ→比选→看板→季报，约 1—2 分钟）
python run_all.py --online   # 先联网：宏观数据采集 + 住宅月报增量检查，再跑全流程
python run_all.py --skip-ppt # 不生成 PPT
```

单步：`python warehouse/build_warehouse.py` → `analysis/indicators.py` → …（顺序见 run_all.py）

**每月更新流程**（住更局月末/次月初发布后）：
1. `python etl/collect_housing_update.py` → 若发现新月份，按提示合并进 `02_Clean_Data` 后重跑 `04_Python/03_clean_data.py`
2. `python run_all.py --online` → 看板/季报自动换数

依赖：Python 3.10+（pandas、numpy、matplotlib、openpyxl、python-pptx、requests、beautifulsoup4、PyYAML、lxml、Pillow）；PPT→PDF 需 LibreOffice。

## 四、怎么迁移

- **换城市**：复制 `config/sources.yaml` → 改 `city` 段与各数据源 URL / 标题关键字（如 70 城的 `target_city`、统计公报列表页）；`dim_region.csv` 换成该市区县与别名；`dq_rules.yaml` 的起止时间与行数区间改一下即可。指标口径（`indicators.yaml`）与全部分析代码不变。
- **换地块**：复制 `config/projects/P2026_091.yaml` → 改 `plot`（土地面积/建面/成交价）、`products`（户型×套数×售价）、成本与节奏 → `python models/compare_plots.py` 自动纳入《拿地比选表》。
- **换季度/月份**：改 `sources.yaml` 的 `city.latest` / `city.quarter`，重跑 `run_all.py`。

## 五、数据与口径要点

- 住宅月度成交（2024-01—2026-11，16 区，544 行）与土地成交（344 条，含住宅 197 条）沿用 02_Clean_Data，入仓时加 `region_code`。
- 宏观：70 城房价指数（武汉，2024-10—2026-11，26 期）、全国房地产市场（2024-12—2026-11，22 期，1 月无单独发布为 1—2 月合并）、LPR（25 期，2024-12—2026-12）、武汉统计公报（2022—2025）。
- `fact_metrics(period, region_code, metric, value, unit, source_id)` 是全部标准指标的唯一出口（当前 3,715 行）。
- 数据契约：`dq_rules.yaml`（107 项检查，PASS 105 / WARN 2 / FAIL 0）。2 条 WARN 为：①分区成交环比 >300% 的 42 条（小基数区及集中网签月，非数据错误，分区合计=全市合计已 PASS）；②全国月度缺 1 月（统计局 1—2 月合并发布，属发布口径）。
- 已知口径缺口：2026-11 补录的 17 宗含住宅用地中 15 宗缺规划建面（覆盖率 11.8%），当月加权楼面价仅按 2 宗有建面地块（132/133 号）计算；潜在供应比在 2026-10（完整口径）为 0.90，11 月口径 0.83 低估。

## 六、模型口径

- 地块引擎与 `06_Financial_Model/武汉光谷091地块投资动态测算模型.xlsx` 完全同口径，091 基准结果逐项一致：收入 140,017.7 万元、净利 15,459.6 万元、净利率 11.04%、全投资 IRR 9.64%、资本金 IRR 13.07%、NPV 2,835 万元、保本售价 18,295 元/㎡、10% 净利率售价 21,562 元/㎡。
- **追加资本金机制**（本轮修正）：开发贷额度 = 项目总投入的 60%（091 为 59,366 万元），额度用尽后仍为负的现金流缺口由股东追加资本金补足（不再隐含“无成本透支”），追加额计入资本金 IRR，期末现金余额不再为负。091 结果：现房销售利息 5,692 万元、追加 4,800 万元、全投资 IRR 6.86%、资本金 IRR 8.62%；回款延迟 3 月利息 4,322 万元、追加 5,351 万元、全投资 IRR 8.37%、资本金 IRR 11.02%；基准情景追加为 0。
- 保本售价 / 10% 净利率售价采用与 Excel 07 表一致的静态口径（财务费用取基准情景利息合计，不再二分求解），Excel 与引擎完全一致。
- **土地同比口径**：跨年比较一律使用同期口径（2025 年 1—11 月 62 宗 / 溢价 6 宗 9.7% vs 2026 年 1—11 月 49 宗 / 溢价 8 宗 16.3%）；2025 年 12 月单月集中成交 85 宗、438.2 亿元，不得用 2025 全年（147 宗、8.8%）直接对比。
- 132/133/063 的售价、建安（133/063 按高层 4,800 元/㎡）为**示例假设（待调研校准）**，不构成投资建议。