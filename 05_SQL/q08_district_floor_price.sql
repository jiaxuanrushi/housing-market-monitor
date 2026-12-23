-- Q08 各区域加权平均楼面价（知识点：聚合计算，加权均价 = Σ成交总价 / Σ规划建面）
-- 口径：含住宅用途地块（is_residential=1），2025-01-01 至 2026-11-30，仅统计有规划建面的地块
SELECT
    district                                         AS 区域,
    COUNT(*)                                         AS 地块数,
    ROUND(SUM(transaction_price) / 10000.0, 2)       AS 成交总价_亿元,
    ROUND(SUM(planned_gfa) / 10000.0, 2)             AS 规划建面_万m2,
    ROUND(SUM(transaction_price) * 10000.0 / SUM(planned_gfa), 0) AS 加权平均楼面价_元每m2
FROM land_transactions
WHERE is_residential = 1
  AND planned_gfa IS NOT NULL
  AND transaction_date BETWEEN '2025-01-01' AND '2026-11-30'
GROUP BY district
HAVING COUNT(*) >= 3
ORDER BY 加权平均楼面价_元每m2 DESC;
