-- Q06 每个月成交量前三名区域（知识点：RANK 窗口排序）
WITH r AS (
    SELECT
        month,
        district,
        housing_area,
        RANK() OVER (PARTITION BY month ORDER BY housing_area DESC) AS rk
    FROM housing_monthly
)
SELECT
    month    AS 月份,
    rk       AS 名次,
    district AS 区域,
    ROUND(housing_area, 0) AS 成交面积_m2
FROM r
WHERE rk <= 3
  AND month BETWEEN '2025-01' AND '2026-11'
ORDER BY month, rk;
