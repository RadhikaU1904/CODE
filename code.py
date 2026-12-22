WITH m AS (
  SELECT
    metric_name,
    SUM(numerator_value_ty)   AS num_ty,
    SUM(numerator_value_ly)   AS num_ly,
    SUM(denominator_value_ty) AS den_ty,
    SUM(denominator_value_ly) AS den_ly
  FROM `wmt-hnw-bi-user-prod.team_wmt_hw_agg_prod.market_bus_growth_metric`
  WHERE calendar_date BETWEEN '2026-01-31' AND '2026-12-21'
  GROUP BY metric_name
)
SELECT
  metric_name,
  CASE WHEN den_ty IS NULL OR den_ty = 0 THEN 'count' ELSE 'rate' END AS type,

  -- counts (Net Sales, Scripts, Visits, IMZ ...)
  CASE
    WHEN ABS(num_ty) >= 1e9 THEN CONCAT(CAST(ROUND(num_ty/1e9, 2) AS STRING), 'B')
    WHEN ABS(num_ty) >= 1e6 THEN CONCAT(CAST(ROUND(num_ty/1e6, 2) AS STRING), 'M')
    WHEN ABS(num_ty) >= 1e3 THEN CONCAT(CAST(ROUND(num_ty/1e3, 2) AS STRING), 'K')
    ELSE CAST(ROUND(num_ty, 2) AS STRING) END AS ty,
  CASE
    WHEN ABS(num_ly) >= 1e9 THEN CONCAT(CAST(ROUND(num_ly/1e9, 2) AS STRING), 'B')
    WHEN ABS(num_ly) >= 1e6 THEN CONCAT(CAST(ROUND(num_ly/1e6, 2) AS STRING), 'M')
    WHEN ABS(num_ly) >= 1e3 THEN CONCAT(CAST(ROUND(num_ly/1e3, 2) AS STRING), 'K')
    ELSE CAST(ROUND(num_ly, 2) AS STRING) END AS ly,
  ROUND(100 * (SAFE_DIVIDE(num_ty, num_ly) - 1), 1) AS count_change_pct,

  -- rates (Out of Stock Rate, Transfer Rate, Penetration ...)
  ROUND(100 * SAFE_DIVIDE(num_ty, den_ty), 2) AS rate_ty_pct,
  ROUND(100 * SAFE_DIVIDE(num_ly, den_ly), 2) AS rate_ly_pct,
  ROUND(100 * SAFE_DIVIDE(num_ty, den_ty) - 100 * SAFE_DIVIDE(num_ly, den_ly), 2) AS rate_change_pts,
  ROUND(100 * (SAFE_DIVIDE(SAFE_DIVIDE(num_ty, den_ty), SAFE_DIVIDE(num_ly, den_ly)) - 1), 1) AS rate_change_pct
FROM m
ORDER BY type, metric_name;