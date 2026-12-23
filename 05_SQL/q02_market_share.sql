-- Q02 各区域月度成交市场份额（知识点：SUM() OVER 窗口函数）
-- 分母为该月全部区域之和（即全市合计），与 city_monthly_total 核对一致
SELECT
    month                                        AS 月份,
    district                                     AS 区域,
    housing_units                                AS 成交套数,
    SUM(housing_units) OVER (PARTITION BY month) AS 当月全市套数,
    ROUND(100.0 * housing_units /
          SUM(housing_units) OVER (PARTITION BY month), 2) AS 套数市场份额_pct,
    ROUND(100.0 * housing_area /
          SUM(housing_area) OVER (PARTITION BY month), 2)   AS 面积市场份额_pct
FROM housing_monthly
ORDER BY month, 面积市场份额_pct DESC;
