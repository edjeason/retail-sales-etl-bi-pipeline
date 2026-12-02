-- =============================================================================
-- Step 3: Analytical SQL KPI Queries for Retail Sales & Profitability
-- Database: data/retail_analytics.db (SQLite)
-- Author  : Edjeason Prado Bilan
-- =============================================================================

-- [QUERY: yearly_trends]
-- 1. Year-over-Year Revenue, Profit, Margin %, Shipping Lead Time & Loss Rate
SELECT
    order_year                                              AS year,
    COUNT(DISTINCT order_id)                                AS total_orders,
    COUNT(*)                                                AS line_items,
    ROUND(SUM(sales), 2)                                    AS total_sales,
    ROUND(SUM(profit), 2)                                   AS total_profit,
    ROUND((SUM(profit) / SUM(sales)) * 100.0, 2)            AS profit_margin_pct,
    ROUND(AVG(ship_days), 2)                                AS avg_ship_days,
    ROUND(AVG(is_loss_order) * 100.0, 2)                    AS loss_item_pct
FROM orders_clean
GROUP BY order_year
ORDER BY order_year;


-- [QUERY: regional_performance]
-- 2. Regional Sales, Profitability, Discounting & Shipping Efficiency
SELECT
    region,
    COUNT(DISTINCT order_id)                                AS total_orders,
    ROUND(SUM(sales), 2)                                    AS total_sales,
    ROUND(SUM(profit), 2)                                   AS total_profit,
    ROUND((SUM(profit) / SUM(sales)) * 100.0, 2)            AS profit_margin_pct,
    ROUND(AVG(discount) * 100.0, 2)                         AS avg_discount_pct,
    ROUND(AVG(ship_days), 2)                                AS avg_ship_days,
    SUM(is_loss_order)                                      AS loss_line_items
FROM orders_clean
GROUP BY region
ORDER BY total_profit DESC;


-- [QUERY: subcategory_profitability]
-- 3. Product Category & Sub-Category Profitability Ranking (Exposes Loss Drivers)
SELECT
    category,
    sub_category,
    COUNT(*)                                                AS line_items,
    ROUND(SUM(sales), 2)                                    AS total_sales,
    ROUND(SUM(profit), 2)                                   AS total_profit,
    ROUND((SUM(profit) / SUM(sales)) * 100.0, 2)            AS profit_margin_pct,
    ROUND(AVG(discount) * 100.0, 2)                         AS avg_discount_pct,
    SUM(is_loss_order)                                      AS loss_items
FROM orders_clean
GROUP BY category, sub_category
ORDER BY total_profit ASC;


-- [QUERY: discount_impact]
-- 4. Discount Tier Impact on Profitability (Pinpoints the Break-Even Threshold)
WITH bucketed AS (
    SELECT
        CASE
            WHEN discount = 0                 THEN '1. No Discount (0%)'
            WHEN discount <= 0.20             THEN '2. Low Discount (1%-20%)'
            WHEN discount <= 0.40             THEN '3. Mid Discount (21%-40%)'
            ELSE                                   '4. Heavy Discount (>40%)'
        END AS discount_tier,
        sales,
        profit,
        is_loss_order
    FROM orders_clean
)
SELECT
    discount_tier,
    COUNT(*)                                                AS line_items,
    ROUND(SUM(sales), 2)                                    AS total_sales,
    ROUND(SUM(profit), 2)                                   AS total_profit,
    ROUND((SUM(profit) / SUM(sales)) * 100.0, 2)            AS profit_margin_pct,
    ROUND(AVG(is_loss_order) * 100.0, 2)                    AS loss_rate_pct
FROM bucketed
GROUP BY discount_tier
ORDER BY discount_tier;


-- [QUERY: data_quality_summary]
-- 5. Data Quality Audit Summary from ETL Quarantine Log
SELECT
    severity,
    issue_type,
    COUNT(*)                                                AS affected_rows,
    MIN(raw_row_num)                                        AS first_csv_row,
    MAX(raw_row_num)                                        AS last_csv_row
FROM data_quality_log
GROUP BY severity, issue_type
ORDER BY severity DESC, affected_rows DESC;
