-- Q03 各区域月度成交环比（知识点：LAG 取上一期）
WITH x AS (
    SELECT
        month,
        district,
        housing_area,
        LAG(housing_area) OVER (PARTITION BY district ORDER BY month) AS prev_area
    FROM housing_monthly
)
SELECT
    month       AS 月份,
    district    AS 区域,
    ROUND(housing_area, 0) AS 本月成交面积_m2,
    ROUND(prev_area, 0)    AS 上月成交面积_m2,
    ROUND(100.0 * (housing_area - prev_area) / NULLIF(prev_area, 0), 1) AS 环比_pct
FROM x
WHERE month BETWEEN '2025-01' AND '2026-11'
ORDER BY district, month;
