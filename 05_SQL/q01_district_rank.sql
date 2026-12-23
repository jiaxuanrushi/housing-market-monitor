-- Q01 武汉各区域累计成交排名（知识点：GROUP BY）
-- 统计区间：2025-01 至 2026-11（23个月），按商品住房成交面积降序
SELECT
    district                                   AS 区域,
    SUM(housing_units)                         AS 累计成交套数,
    ROUND(SUM(housing_area) / 10000.0, 2)      AS 累计成交面积_万m2,
    ROUND(SUM(housing_area) / NULLIF(SUM(housing_units), 0), 1) AS 套均面积_m2,
    ROUND(100.0 * SUM(housing_area) /
          (SELECT SUM(housing_area) FROM housing_monthly WHERE month BETWEEN '2025-01' AND '2026-11'), 2) AS 面积份额_pct
FROM housing_monthly
WHERE month BETWEEN '2025-01' AND '2026-11'
GROUP BY district
ORDER BY 累计成交面积_万m2 DESC;
