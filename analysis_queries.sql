/* ============================================================
   SALES ANALYSIS - SQL QUERIES
   Database: data/sales.db (SQLite)
   Tables: orders, products, customers, stores
   ============================================================ */

-- ------------------------------------------------------------
-- 1. MONTHLY REVENUE & PROFIT TREND
-- ------------------------------------------------------------
SELECT
    strftime('%Y-%m', order_date)              AS month,
    ROUND(SUM(net_sales), 2)                   AS revenue,
    ROUND(SUM(profit), 2)                      AS profit,
    ROUND(SUM(profit) * 100.0 / SUM(net_sales), 2) AS profit_margin_pct,
    COUNT(DISTINCT order_id)                   AS order_count
FROM orders
GROUP BY month
ORDER BY month;


-- ------------------------------------------------------------
-- 2. REVENUE BY PRODUCT CATEGORY
-- ------------------------------------------------------------
SELECT
    p.category,
    ROUND(SUM(o.net_sales), 2)        AS revenue,
    ROUND(SUM(o.profit), 2)           AS profit,
    SUM(o.quantity)                   AS units_sold,
    COUNT(DISTINCT o.order_id)        AS orders
FROM orders o
JOIN products p ON p.product_id = o.product_id
GROUP BY p.category
ORDER BY revenue DESC;


-- ------------------------------------------------------------
-- 3. TOP 10 PRODUCTS BY REVENUE
-- ------------------------------------------------------------
SELECT
    p.product_name,
    p.category,
    ROUND(SUM(o.net_sales), 2) AS revenue,
    SUM(o.quantity)            AS units_sold,
    ROUND(SUM(o.profit), 2)    AS profit
FROM orders o
JOIN products p ON p.product_id = o.product_id
GROUP BY p.product_id
ORDER BY revenue DESC
LIMIT 10;


-- ------------------------------------------------------------
-- 4. SALES BY REGION & STORE
-- ------------------------------------------------------------
SELECT
    s.region,
    s.store_name,
    ROUND(SUM(o.net_sales), 2) AS revenue,
    ROUND(SUM(o.profit), 2)    AS profit,
    COUNT(DISTINCT o.order_id) AS orders
FROM orders o
JOIN stores s ON s.store_id = o.store_id
GROUP BY s.store_id
ORDER BY revenue DESC;


-- ------------------------------------------------------------
-- 5. CUSTOMER SEGMENT PERFORMANCE
-- ------------------------------------------------------------
SELECT
    c.segment,
    COUNT(DISTINCT c.customer_id)                              AS customers,
    COUNT(DISTINCT o.order_id)                                 AS orders,
    ROUND(SUM(o.net_sales), 2)                                 AS revenue,
    ROUND(SUM(o.net_sales) / COUNT(DISTINCT o.order_id), 2)    AS avg_order_value,
    ROUND(SUM(o.net_sales) / COUNT(DISTINCT c.customer_id), 2) AS revenue_per_customer
FROM orders o
JOIN customers c ON c.customer_id = o.customer_id
GROUP BY c.segment
ORDER BY revenue DESC;


-- ------------------------------------------------------------
-- 6. TOP 20 CUSTOMERS BY LIFETIME VALUE
-- ------------------------------------------------------------
SELECT
    c.customer_id,
    c.customer_name,
    c.segment,
    c.region,
    COUNT(DISTINCT o.order_id) AS order_count,
    ROUND(SUM(o.net_sales), 2) AS lifetime_value
FROM orders o
JOIN customers c ON c.customer_id = o.customer_id
GROUP BY c.customer_id
ORDER BY lifetime_value DESC
LIMIT 20;


-- ------------------------------------------------------------
-- 7. YEAR-OVER-YEAR GROWTH BY CATEGORY
-- ------------------------------------------------------------
WITH yearly AS (
    SELECT
        strftime('%Y', o.order_date) AS year,
        p.category,
        SUM(o.net_sales) AS revenue
    FROM orders o
    JOIN products p ON p.product_id = o.product_id
    GROUP BY year, p.category
)
SELECT
    category,
    year,
    ROUND(revenue, 2) AS revenue,
    ROUND(
        (revenue - LAG(revenue) OVER (PARTITION BY category ORDER BY year))
        * 100.0 / LAG(revenue) OVER (PARTITION BY category ORDER BY year), 2
    ) AS yoy_growth_pct
FROM yearly
ORDER BY category, year;


-- ------------------------------------------------------------
-- 8. DISCOUNT IMPACT ANALYSIS
-- ------------------------------------------------------------
SELECT
    CASE
        WHEN discount_pct IS NULL OR discount_pct = 0 THEN 'No Discount'
        WHEN discount_pct <= 0.10 THEN 'Low (≤10%)'
        ELSE 'High (>10%)'
    END AS discount_tier,
    COUNT(*)                                AS line_items,
    ROUND(SUM(net_sales), 2)                AS revenue,
    ROUND(AVG(profit / net_sales) * 100, 2)  AS avg_profit_margin_pct
FROM orders
WHERE net_sales > 0
GROUP BY discount_tier
ORDER BY revenue DESC;


-- ------------------------------------------------------------
-- 9. MONTHLY SALES BY REGION (PIVOT-STYLE)
-- ------------------------------------------------------------
SELECT
    strftime('%Y-%m', o.order_date) AS month,
    s.region,
    ROUND(SUM(o.net_sales), 2) AS revenue
FROM orders o
JOIN stores s ON s.store_id = o.store_id
GROUP BY month, s.region
ORDER BY month, s.region;


-- ------------------------------------------------------------
-- 10. CUSTOMER COHORT - REPEAT PURCHASE RATE
-- ------------------------------------------------------------
WITH customer_orders AS (
    SELECT customer_id, COUNT(DISTINCT order_id) AS n_orders
    FROM orders
    GROUP BY customer_id
)
SELECT
    CASE WHEN n_orders = 1 THEN 'One-time' ELSE 'Repeat' END AS customer_type,
    COUNT(*) AS num_customers,
    ROUND(COUNT(*) * 100.0 / (SELECT COUNT(*) FROM customer_orders), 2) AS pct_of_customers
FROM customer_orders
GROUP BY customer_type;
