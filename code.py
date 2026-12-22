SELECT
  ROUND(100*SAFE_DIVIDE(SUM(numerator_value_ty), SUM(denominator_value_ty)), 2) AS rate_ty,
  ROUND(100*SAFE_DIVIDE(SUM(numerator_value_ly), SUM(denominator_value_ly)), 2) AS rate_ly
FROM `wmt-hnw-bi-user-prod.team_wmt_hw_agg_prod.market_bus_growth_metric`
WHERE metric_name = 'sales_conversion'
  AND calendar_date BETWEEN '2026-01-31' AND '2026-12-21'
  AND op_company_code = 'WMT-US';