-- Q07 市场份额增长最快的区域（知识点：CTE 分层汇总 + 份额对比）
WITH base AS (
    SELECT district, SUM(housing_area) AS area
    FROM housing_monthly
    WHERE month BETWEEN '2025-01' AND '2025-11'
    GROUP BY district
),
cur AS (
    SELECT district, SUM(housing_area) AS area
    FROM housing_monthly
    WHERE month BETWEEN '2026-01' AND '2026-11'
    GROUP BY district
),
tb AS (SELECT SUM(area) AS total FROM base),
tc AS (SELECT SUM(area) AS total FROM cur)
SELECT
    cur.district                                                    AS 区域,
    ROUND(100.0 * base.area / tb.total, 2)                          AS 份额_2025年1_11月_pct,
    ROUND(100.0 * cur.area / tc.total, 2)                           AS 份额_2026年1_11月_pct,
    ROUND(100.0 * cur.area / tc.total - 100.0 * base.area / tb.total, 2) AS 份额变化_百分点,
    ROUND(100.0 * (cur.area / base.area - 1), 1)                    AS 成交面积同比_pct
FROM cur
JOIN base ON base.district = cur.district
CROSS JOIN tb CROSS JOIN tc
ORDER BY 份额变化_百分点 DESC;
