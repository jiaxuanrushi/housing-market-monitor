# 住宅市场监测与土地投资测算工具包

**Housing Market Monitor · 从公开数据到可复算的市场研判与投资测算**

[![smoke-test](https://github.com/jiaxuanrushi/housing-market-monitor/actions/workflows/smoke.yml/badge.svg)](https://github.com/jiaxuanrushi/housing-market-monitor/actions/workflows/smoke.yml)
[![GitHub Pages](https://img.shields.io/badge/Pages-online-1F3864)](https://jiaxuanrushi.github.io/housing-market-monitor/)
[![Python](https://img.shields.io/badge/Python-3.10%2B-2E86AB)](requirements.txt)
[![License](https://img.shields.io/badge/License-MIT%20%2B%20CC%20BY--NC%204.0-C9A227)](LICENSE)

一个可直接运行、可替换城市配置的房地产研究工作台：把政府公开的住宅成交与土地出让数据，加工成 **SQLite 数据库 → 指标与评分卡 → 投资测算模型 → 月度看板/季度报告 → 客户调研与竞品监测库**。仓库内置一套完整的武汉数据快照（2024-01 至 2026-11）作为可复现示例，同时把城市、区域、数据源和地块参数全部放进配置文件，方便迁移到其他城市或其他地块。

**在线主页**：<https://jiaxuanrushi.github.io/housing-market-monitor/>

---

## 能做什么

| 能力 | 说明 | 入口 |
|---|---|---|
| **数据管道** | 官方网页存档 → 清洗核验 → SQLite 数据库；住宅月度成交 35 个月 × 16 区（544 条），土地成交 344 宗（含住宅 197 宗） | `01_Raw_Data` → `04_Python` |
| **SQL 分析** | 12 道分析查询：窗口函数、CTE、同比环比、份额变化、土地与住宅联动 | `05_SQL/` |
| **投资测算** | 9 表联动 Excel 模型 + Python 参数化引擎；三情景现金流、追加资本金、敏感性、多地块比选 | `06_Financial_Model`、`10_City_Monitor/models` |
| **城市监测** | 配置驱动 ETL → 数仓 → 指标长表 → 16 区健康度评分卡 → 宏观联动 → 107 项数据质量校验 → 看板与季报 | `10_City_Monitor/` |
| **客户研究** | 问卷设计、PSM 价格敏感度、要素重要性、深访工具包与自动分析脚本（内置演示数据） | `11_Customer_Research/` |
| **竞品监测** | 7 表标准化工作簿 + 采集 SOP，覆盖 12 个竞品项目，可按月滚动更新 | `12_Competitor_Monitor/` |
| **报告模板** | 周报、竞品月报、地块速研、踩盘记录、客户需求简报 5 类可复用模板 | `13_Report_Templates/` |

## 快速开始

需要 **Python 3.10+**（Windows / macOS / Linux 均可）。重出 PDF 或动态 Excel 时需本机安装 **LibreOffice**。

```bash
git clone https://github.com/jiaxuanrushi/housing-market-monitor.git
cd housing-market-monitor
pip install -r requirements.txt

# 1) 12 道 SQL 全部重跑（写入 05_SQL/results/ 与 SQL分析结果.md）
cd 05_SQL && python run_all_queries.py && cd ..

# 2) 城市监测离线全流程：数仓 → 指标 → 评分卡 → 宏观 → 数据质量 → 比选 → 看板 → 季报
cd 10_City_Monitor && python run_all.py --skip-ppt && cd ..

# 3) 091 号地块单地块专题重跑（可选；含联网采集，可加 --skip-collect）
cd 04_Python && python main.py --skip-collect && cd ..

# 4) 重建竞品监测工作簿
cd 12_Competitor_Monitor && python scripts/build_competitor_monitor.py && cd ..
```

也可以直接打开现成结果：

- **月度看板（单文件 HTML）**：[`08_Report/武汉楼市月度监测看板_2026-11.html`](08_Report/武汉楼市月度监测看板_2026-11.html)
- **季度研判（PDF / PPT）**：[`08_Report/武汉房地产市场季度研判_2026Q4.pdf`](08_Report/武汉房地产市场季度研判_2026Q4.pdf)
- **091 号地块专题（18 页 PDF / PPT）**：[`08_Report/武汉住宅市场区域分化与光谷中心城投资机会研究_P2026_091号地块.pdf`](08_Report/武汉住宅市场区域分化与光谷中心城投资机会研究_P2026_091号地块.pdf)
- **动态 Excel 模型**：[`06_Financial_Model/武汉光谷091地块投资动态测算模型.xlsx`](06_Financial_Model/武汉光谷091地块投资动态测算模型.xlsx)
- **多地块比选表**：[`10_City_Monitor/output/拿地比选表.xlsx`](10_City_Monitor/output/拿地比选表.xlsx)

## 输出预览

![武汉 16 区楼市健康度评分卡](10_City_Monitor/output/charts/scorecard.png)

![四宗光谷地块拿地比选](10_City_Monitor/output/charts/plot_compare.png)

## 仓库结构

| 目录 | 内容 |
|---|---|
| `01_Raw_Data/` | 官方原始网页存档、解析中间表与来源清单 |
| `02_Clean_Data/` | 清洗结果：住宅月度、土地成交、竞品报价、分析明细与汇总 Excel |
| `03_Database/` | `wuhan_housing.db`（SQLite：事实表、视图、来源日志） |
| `04_Python/` | 采集、清洗、核验、建库、分析、可视化、Excel/PPT 生成脚本与 `main.py` |
| `05_SQL/` | `q01`—`q12` 分析查询、`run_all_queries.py`、结果 CSV 与 `SQL分析结果.md` |
| `06_Financial_Model/` | 091 号地块 9 表动态测算模型（公式联动、三情景、追加资本金、敏感性） |
| `07_Charts/` | 单地块研究的 12 张核心图表 |
| `08_Report/` | 单地块专题、季度研判 PPT/PDF、月度看板 HTML |
| `09_Documentation/` | 数据字典、来源清单、质量核验、研究方法、城市迁移指南 |
| `10_City_Monitor/` | 配置驱动的城市监测体系：`config/` → `etl/` → `warehouse/` → `analysis/` → `models/` → `reporting/` |
| `11_Customer_Research/` | 问卷、深访工具包、PSM/分群分析脚本与示例报告（演示数据） |
| `12_Competitor_Monitor/` | 竞品动态监测工作簿与重建脚本（12 盘，7 表） |
| `13_Report_Templates/` | 5 类研究报告模板与公开数据样例 |
| `index.html` | GitHub Pages 静态主页 |
| `CHANGELOG.md` / `ROADMAP.md` / `CONTRIBUTING.md` | 版本记录、路线图、贡献指南 |

## 复用到其他城市或地块

这套工具链把“城市”和“地块”都视为配置参数，而不是写死在代码里：

- **换城市**：修改 `10_City_Monitor/config/sources.yaml`（城市信息、数据源 URL、目标城市、时间范围）、`dim_region.csv`（区县与别名）、`dq_rules.yaml`（数据契约）；指标口径与全部分析代码保持不变。详细步骤与字段样例见 [`09_Documentation/迁移到其他城市指南.md`](09_Documentation/迁移到其他城市指南.md)。
- **换地块**：复制 `10_City_Monitor/config/projects/P2026_091.yaml` 为新的参数卡，修改 `plot`（土地面积、计容建面、成交价）、`products`（户型 × 套数 × 售价）、成本与开发节奏，运行 `python models/compare_plots.py` 即可纳入比选表与机会地图。
- **换城市竞品库**：复制 `12_Competitor_Monitor/scripts/build_competitor_monitor.py`，替换项目名单与公开数据，重生成同结构工作簿。
- **换调研对象**：替换 `11_Customer_Research/config/` 中的面积段、板块与竞品名单；把真实问卷导出为 `data/survey_responses.csv`（`is_demo=0`）后重跑分析脚本。

## 内置示例：091 号地块的分析链

仓库用 P(2026)091 号地块（光谷中心城，2026-10-16 成交，溢价 33.14%、楼面价 8,737 元/㎡）演示从市场到测算的完整链条：

- **市场**：2026 年 1—11 月武汉商品住房成交 939 万㎡、同比 −3.9%，区域分化显著；东湖高新区成交同比 +225%，但包含 3 月集中网签 4,046 套（占其 1—11 月套数 25.4%），套均由 125.5 ㎡ 降至 119.6 ㎡，不能直接读作“改善需求旺盛”。
- **土地**：2026 年 1—11 月含住宅用地溢价宗数占比 16.3%（8/49），2025 年同期为 9.7%（6/62）；跨年比较统一使用同期口径。
- **基准测算**：加权售价 21,970 元/㎡，净利率 11.0%、全投资 IRR 9.6%、资本金 IRR 13.1%；保本售价 18,295 元/㎡，实现 10% 净利率需售价 21,562 元/㎡。
- **制度情景**：现房销售情景下开发贷额度用尽后需追加资本金约 4,800 万元，全投资 IRR 降至 6.9%；回到 8% 需售价约 22,800 元/㎡（反推临界值 22,772 元/㎡，其他条件不变）。

完整方法与假设见 [`09_Documentation/研究方法说明.md`](09_Documentation/研究方法说明.md) 与 [`10_City_Monitor/README.md`](10_City_Monitor/README.md)。

## 数据与质量

- **住宅成交**：武汉市住房和城市更新局《新建商品房成交统计情况》（2024-01—2026-11，16 个统计区域）。
- **土地成交**：武汉市自然资源和城乡建设局成交信息表 + 中国土地市场网成交公示补录，共 344 条（含住宅 197 条）。
- **宏观数据**：国家统计局 70 城房价指数（武汉）、全国房地产市场月度数据、中国人民银行 LPR、武汉统计年鉴/公报。
- **数据契约**：`10_City_Monitor/warehouse/dq_check.py` 自动执行 107 项校验（主键、非空、值域、覆盖度、合计核对、异常阈值），结果见 [`10_City_Monitor/output/数据质量检查报告.md`](10_City_Monitor/output/数据质量检查报告.md)。
- **持续集成**：每次 push / PR 自动运行 12 道 SQL、城市监测离线全流程与竞品工作簿重建，并断言关键输出存在（`.github/workflows/smoke.yml`）；`main` 通过后自动同步 `gh-pages` 刷新在线主页。

## 边界与使用须知

- **客户调研为演示数据**：`11_Customer_Research/data/survey_responses_demo.csv` 的 120 份问卷为随机生成的模拟数据（`is_demo=1`），仅用于验证“问卷 → PSM → 报告”的方法链路，不代表真实市场调研结果；未回收真实样本前不得作为需求结论引用。
- **公开信息**：竞品监测库仅汇总公开报价、公开点评与公开成交信息，不含内部折扣、渠道佣金或客户个人信息；“待采集”字段不凭印象填数。
- **示例假设**：地块测算中的售价、建安成本、税费、去化节奏与融资结构为可研假设，需以实际调研与项目条件校准；报告样例中 132 号地块为成交后复盘。
- **不构成投资建议**：本仓库全部内容仅用于研究方法展示与工具复用，不构成任何投资建议。

## 参与贡献与许可

欢迎通过 Issue 反馈数据问题、迁移案例或功能建议；提交代码前请阅读 [`CONTRIBUTING.md`](CONTRIBUTING.md)。后续计划见 [`ROADMAP.md`](ROADMAP.md)。

- 代码与脚本：MIT License
- 报告正文、图表与文档：CC BY-NC 4.0
- 引用的政府公开统计数据与第三方平台信息，版权归原发布方所有