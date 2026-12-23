-- Q05 连续三个月成交趋势（知识点：滚动窗口 ROWS BETWEEN 2 PRECEDING AND CURRENT ROW）
WITH x AS (
    SELECT
        month,
        district,
        housing_area,
        AVG(housing_area) OVER (
            PARTITION BY district ORDER BY month
            ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
        ) AS ma3,
        COUNT(*) OVER (
            PARTITION BY district ORDER BY month
            ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
        ) AS n_months
    FROM housing_monthly
)
SELECT
    month    AS 月份,
    district AS 区域,
    ROUND(housing_area, 0) AS 当月成交面积_m2,
    ROUND(ma3, 0)          AS 三月移动平均_m2,
    ROUND(100.0 * (housing_area - ma3) / NULLIF(ma3, 0), 1) AS 偏离移动平均_pct
FROM x
WHERE month BETWEEN '2025-03' AND '2026-11'
  AND n_months = 3
ORDER BY district, month;
