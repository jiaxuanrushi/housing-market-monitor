-- Q04 各区域成交同比（知识点：自连接，当前月连接上年同月）
SELECT
    cur.month       AS 月份,
    cur.district    AS 区域,
    ROUND(cur.housing_area, 0)  AS 本月成交面积_m2,
    ROUND(prev.housing_area, 0) AS 上年同月成交面积_m2,
    ROUND(100.0 * (cur.housing_area - prev.housing_area) / NULLIF(prev.housing_area, 0), 1) AS 同比_pct
FROM housing_monthly cur
JOIN housing_monthly prev
  ON prev.district = cur.district
 AND prev.month = printf('%04d-%02d', CAST(substr(cur.month, 1, 4) AS INTEGER) - 1,
                                        CAST(substr(cur.month, 6, 2) AS INTEGER))
WHERE cur.month BETWEEN '2025-01' AND '2026-11'
ORDER BY cur.district, cur.month;
