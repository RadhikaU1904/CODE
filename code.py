#SAM'S data exists in table
SELECT op_company_code, COUNT(*) AS row_count
FROM `wmt-hnw-bi-user-prod.team_wmt_hw_agg_prod.market_bus_growth_metric`
WHERE calendar_date BETWEEN '2026-01-31' AND '2026-12-21'
GROUP BY op_company_code
ORDER BY row_count DESC;

# Which metrics have it
SELECT metric_name, op_company_code, COUNT(*) AS row_count
FROM `wmt-hnw-bi-user-prod.team_wmt_hw_agg_prod.market_bus_growth_metric`
WHERE calendar_date BETWEEN '2026-01-31' AND '2026-12-21'
  AND (op_company_code IN ('SAMS', 'SAMS-US') OR op_company_code IS NULL)
GROUP BY metric_name, op_company_code
ORDER BY metric_name;


# All vs Walmart Only
SELECT
  metric_name,
  -- all rows (Walmart + Sam's + null)
  ROUND(SUM(numerator_value_ty), 2) AS all_num_ty,
  ROUND(100*SAFE_DIVIDE(SUM(numerator_value_ty), SUM(denominator_value_ty)), 2) AS all_rate_ty,
  -- Walmart only
  ROUND(SUM(IF(op_company_code = 'WMT-US', numerator_value_ty, 0)), 2) AS wmt_num_ty,
  ROUND(100*SAFE_DIVIDE(
        SUM(IF(op_company_code = 'WMT-US', numerator_value_ty, 0)),
        SUM(IF(op_company_code = 'WMT-US', denominator_value_ty, 0))), 2) AS wmt_rate_ty
FROM `wmt-hnw-bi-user-prod.team_wmt_hw_agg_prod.market_bus_growth_metric`
WHERE calendar_date BETWEEN '2026-01-31' AND '2026-12-21'
  AND (metric_name IN (
        'classic_fill_utilisation','complete_adj_scripts_sold','complete_scripts_sold',
        'doorstep_rts','imz_administered_from_rec','imz_per_encounter','patient_conversion',
        'perc_imz_from_rec','sales_conversion','click_thru_rate','msg_sent',
        'script_plan_itp_numbers','script_plan_numbers')
       OR metric_name LIKE 'patients_aggreeing%')
GROUP BY metric_name
ORDER BY metric_name;
