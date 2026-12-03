Subject: H&W Weekly Trade Report – Power BI vs Databricks validation (Dec 3, 2026)

Hi Venkat,

Here is today's validation of the H&W Weekly Trade Report, Power BI vs Databricks.

As of: Dec 3, 2026, 10:11 AM CST
Week: Week 44 WTD (Sat Nov 28 – Wed Dec 2, 2026, 5 of 7 days). Both reports show the same week and dates.

Result: 853 numbers compared. 848 match (2 of these differ only in style, like the $ sign). 5 do not match (99.4% match).

The 5 that don't match:
1. Executive Summary – Rx Delivery Penetration, pts vs LY: Databricks 2.7 vs Power BI 2.46
2. Sales & Volume – New Rx Accounts vs LY, Week: 11.0% vs 11.1%
3. Sales & Volume – New Rx Accounts vs LY, MTD: 12.1% vs 12.3%
4. Category & Operations – Warranty Conversion vs LY: -8.7 vs -8.6
5. Rx Delivery – Funnel Placed Orders, Week: 280.4K vs 280.3K

Notes:
- Rx Delivery Penetration: Power BI's own Geography scorecard shows 2.7 for the same metric today, so the 2.46 looks like an issue with that one Power BI KPI card, not the data.
- Geography tab matches 100% today.
- Placed Orders has been 0.1K higher in Databricks on Nov 30, Dec 1 and today.
- Power BI's O-NHM column in Rx Delivery by Geography was not checked today. Map regions with no label in Power BI were not compared.

The Excel with all details and the chart are attached.

Thanks,
Radhika