-- Q10 房企拿地金额排行榜（知识点：GROUP BY 聚合 + 集团归属字段）
-- 口径：含住宅用途地块，2025-01-01 至 2026-11-30；developer 为公告原始竞得人（项目公司）
SELECT
    developer                                       AS 竞得企业_项目公司,
    developer_group                                 AS 集团归属,
    COUNT(*)                                        AS 地块数,
    ROUND(SUM(transaction_price) / 10000.0, 2)      AS 拿地金额_亿元,
    ROUND(SUM(planned_gfa) / 10000.0, 2)            AS 规划建面_万m2,
    ROUND(SUM(transaction_price) * 10000.0 / NULLIF(SUM(planned_gfa), 0), 0) AS 加权平均楼面价_元每m2,
    ROUND(MAX(premium_rate), 1)                     AS 最高溢价率_pct
FROM land_transactions
WHERE is_residential = 1
  AND transaction_date BETWEEN '2025-01-01' AND '2026-11-30'
GROUP BY developer, developer_group
ORDER BY 拿地金额_亿元 DESC
LIMIT 20;
