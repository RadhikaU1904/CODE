SELECT metric_name, op_company_code, COUNT(*) AS row_count
FROM `wmt-hnw-bi-user-prod.team_wmt_hw_agg_prod.market_bus_growth_metric`
WHERE calendar_date BETWEEN '2026-01-31' AND '2026-12-21'
  AND (op_company_code IN ('SAMS', 'SAMS-US') OR op_company_code IS NULL)
GROUP BY metric_name, op_company_code
ORDER BY metric_name;