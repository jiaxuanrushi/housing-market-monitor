-- Q11 土地市场与住宅市场联合分析（知识点：JOIN 汇总表，避免明细表直接关联导致重复计算）
-- 先把土地与住宅分别按“区域”汇总到同一粒度，再 LEFT JOIN
WITH land AS (
    SELECT district,
           COUNT(*)                              AS land_parcels,
           SUM(transaction_price)                AS land_price_wan,
           SUM(COALESCE(planned_gfa, 0))         AS land_gfa
    FROM land_transactions
    WHERE is_residential = 1
      AND transaction_date BETWEEN '2025-01-01' AND '2026-11-30'
    GROUP BY district
),
hs AS (
    SELECT district,
           SUM(housing_units) AS housing_units,
           SUM(housing_area)  AS housing_area
    FROM housing_monthly
    WHERE month BETWEEN '2025-01' AND '2026-11'
    GROUP BY district
)
SELECT
    hs.district                                              AS 区域,
    ROUND(hs.housing_area / 10000.0, 1)                      AS 商品住房成交面积_万m2,
    COALESCE(l.land_parcels, 0)                              AS 含住宅用地宗数,
    ROUND(COALESCE(l.land_price_wan, 0) / 10000.0, 2)        AS 含住宅用地成交金额_亿元,
    ROUND(COALESCE(l.land_gfa, 0) / 10000.0, 1)              AS 含住宅用地规划建面_万m2,
    ROUND(COALESCE(l.land_gfa, 0) / NULLIF(hs.housing_area, 0), 2) AS 新增供应对成交比
FROM hs
LEFT JOIN land l ON l.district = hs.district
ORDER BY 含住宅用地成交金额_亿元 DESC, 商品住房成交面积_万m2 DESC;
