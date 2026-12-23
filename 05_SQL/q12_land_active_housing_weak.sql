-- Q12 土地活跃但住宅成交走弱的区域（知识点：多层 CTE + 排名窗口 + 条件聚合）
WITH land_2026 AS (
    SELECT district,
           COUNT(*)              AS parcels,
           SUM(transaction_price) AS land_amt
    FROM land_transactions
    WHERE is_residential = 1
      AND transaction_date BETWEEN '2026-01-01' AND '2026-11-30'
    GROUP BY district
),
land_ranked AS (
    SELECT district, parcels, land_amt,
           RANK() OVER (ORDER BY land_amt DESC) AS land_rank
    FROM land_2026
),
housing_yoy AS (
    SELECT district,
           SUM(CASE WHEN month BETWEEN '2026-01' AND '2026-11' THEN housing_area END) AS area_2026,
           SUM(CASE WHEN month BETWEEN '2025-01' AND '2025-11' THEN housing_area END) AS area_2025
    FROM housing_monthly
    GROUP BY district
),
housing_calc AS (
    SELECT district, area_2026, area_2025,
           ROUND(100.0 * (area_2026 - area_2025) / NULLIF(area_2025, 0), 1) AS housing_yoy_pct
    FROM housing_yoy
)
SELECT
    lr.district                                 AS 区域,
    lr.land_rank                                AS 土地成交金额排名_2026,
    lr.parcels                                  AS 含住宅地块数_2026,
    ROUND(lr.land_amt / 10000.0, 2)             AS 土地成交金额_2026_亿元,
    ROUND(hc.area_2026 / 10000.0, 1)            AS 住宅成交面积_2026年1_11月_万m2,
    hc.housing_yoy_pct                          AS 住宅成交面积同比_pct
FROM land_ranked lr
JOIN housing_calc hc ON hc.district = lr.district
WHERE lr.land_rank <= 8
  AND hc.housing_yoy_pct < 0
ORDER BY lr.land_rank;
