-- =====================================================================
-- 10_City_Monitor/warehouse/schema.sql
-- 城市行情数仓 DDL：维度表 + 指标长表 fact_metrics + 应用视图
-- （事实宽表由 build_warehouse.py 用 pandas 写入：fact_housing_sales / fact_city_sales /
--   fact_land / fact_price_index / fact_macro_national / fact_lpr / fact_wuhan_annual / fact_events）
-- =====================================================================

DROP VIEW IF EXISTS v_city_market;
DROP VIEW IF EXISTS v_district_month;
DROP TABLE IF EXISTS dim_region;
DROP TABLE IF EXISTS dim_metric;
DROP TABLE IF EXISTS dim_source;
DROP TABLE IF EXISTS fact_metrics;
DROP TABLE IF EXISTS dq_results;
DROP TABLE IF EXISTS data_source_log;

-- ---------------- 维度 ----------------
CREATE TABLE dim_region (
    region_code  TEXT PRIMARY KEY,
    region_name  TEXT NOT NULL,
    level        TEXT NOT NULL,          -- city / district
    parent_code  TEXT,
    aliases      TEXT
);

CREATE TABLE dim_source (
    source_id  TEXT PRIMARY KEY,
    dataset    TEXT,
    name       TEXT,
    url        TEXT
);

CREATE TABLE dim_metric (
    metric       TEXT PRIMARY KEY,
    name_cn      TEXT NOT NULL,
    unit         TEXT,
    category     TEXT,                   -- 需求 / 供给 / 价格 / 土地 / 宏观 / 财政
    description  TEXT
);

-- ---------------- 指标长表（所有标准指标的唯一出口） ----------------
CREATE TABLE fact_metrics (
    period       TEXT NOT NULL,          -- YYYY-MM（季度用 YYYYQn，年度用 YYYY）
    region_code  TEXT NOT NULL,          -- 对应 dim_region.region_code
    metric       TEXT NOT NULL,          -- 对应 dim_metric.metric
    value        REAL,
    unit         TEXT,
    source_id    TEXT,
    PRIMARY KEY (period, region_code, metric)
);

-- ---------------- 数据质量结果 ----------------
CREATE TABLE dq_results (
    id       INTEGER PRIMARY KEY AUTOINCREMENT,
    dataset  TEXT,
    rule     TEXT,
    status   TEXT,                       -- PASS / WARN / FAIL
    detail   TEXT,
    metric   TEXT
);

CREATE TABLE data_source_log (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    dataset     TEXT,
    period      TEXT,
    url         TEXT,
    status      TEXT,
    rows        INTEGER,
    note        TEXT,
    fetched_at  TEXT
);

-- ---------------- 应用视图 ----------------
-- 分区月度视图：成交 + 全市份额
CREATE VIEW v_district_month AS
SELECT h.month,
       h.region_code,
       r.region_name AS district,
       h.housing_units,
       h.housing_area,
       h.total_units,
       h.total_area,
       h.avg_area,
       ROUND(h.housing_area * 100.0 / NULLIF(c.housing_area, 0), 2) AS share_pct
FROM fact_housing_sales h
JOIN fact_city_sales c ON c.month = h.month
LEFT JOIN dim_region r ON r.region_code = h.region_code;

-- 全市月度视图：成交 + 房价指数 + 全国 + LPR（宏观联动的宽表）
CREATE VIEW v_city_market AS
SELECT c.month,
       c.housing_units,
       c.housing_area,
       c.total_area,
       c.avg_area,
       p.new_mom, p.new_yoy, p.second_mom, p.second_yoy,
       n.sales_area_yoy AS national_sales_area_yoy,
       n.invest_yoy      AS national_invest_yoy,
       n.new_start_yoy   AS national_new_start_yoy,
       n.inventory_wm    AS national_inventory_wm,
       l.lpr_5y,
       l.lpr_1y
FROM fact_city_sales c
LEFT JOIN fact_price_index p ON p.period = c.month
LEFT JOIN fact_macro_national n ON n.period = c.month
LEFT JOIN fact_lpr l ON l.period = c.month;