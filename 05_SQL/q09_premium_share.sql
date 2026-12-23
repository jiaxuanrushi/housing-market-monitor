-- Q09 溢价成交地块占比（知识点：CASE WHEN 条件聚合 + UNION ALL 同期/全年双口径）
-- 说明：跨年比较必须用同期口径（2025年1—11月 vs 2026年1—11月）；
--       2025年12月单月集中成交 85 宗、438.2 亿元，直接拿 2025 全年（147宗、8.8%）
--       与 2026 年 1—11 月（49宗、16.3%）比较会高估收缩幅度，仅作年度参考保留。
WITH scoped AS (
    SELECT '2025年1—11月（同期口径）' AS 统计范围, 1 AS sort_key,
           premium_rate, transaction_price
    FROM land_transactions
    WHERE is_residential = 1 AND premium_rate IS NOT NULL
      AND transaction_year = '2025' AND transaction_month BETWEEN '2025-01' AND '2025-11'
    UNION ALL
    SELECT '2026年1—11月', 2, premium_rate, transaction_price
    FROM land_transactions
    WHERE is_residential = 1 AND premium_rate IS NOT NULL
      AND transaction_year = '2026' AND transaction_month BETWEEN '2026-01' AND '2026-11'
    UNION ALL
    SELECT '2025年全年（年度参考）', 3, premium_rate, transaction_price
    FROM land_transactions
    WHERE is_residential = 1 AND premium_rate IS NOT NULL
      AND transaction_year = '2025'
)
SELECT
    统计范围,
    COUNT(*)                                                               AS 含住宅地块数,
    SUM(CASE WHEN premium_rate > 0 THEN 1 ELSE 0 END)                      AS 溢价地块数,
    ROUND(100.0 * SUM(CASE WHEN premium_rate > 0 THEN 1 ELSE 0 END) / COUNT(*), 1) AS 溢价地块占比_pct,
    ROUND(AVG(CASE WHEN premium_rate > 0 THEN premium_rate END), 2)        AS 溢价地块平均溢价率_pct,
    ROUND(SUM(CASE WHEN premium_rate > 10 THEN transaction_price ELSE 0 END) / 10000.0, 2) AS 高溢价地块成交额_亿元,
    ROUND(SUM(transaction_price) / 10000.0, 1)                             AS 含住宅成交金额_亿元
FROM scoped
GROUP BY 统计范围, sort_key
ORDER BY sort_key;