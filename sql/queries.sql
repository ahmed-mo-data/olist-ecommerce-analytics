-- ============================================================================
-- Olist E-Commerce Analytics — the SQL behind every headline number.
-- Written for SQLite/PostgreSQL-style engines over data/processed/orders_fact.csv
-- (one row per order, already cleaned by src/build_dataset.py).
-- Load it as a table named `orders_fact` to run these.
-- ============================================================================

-- 0. Sanity: row count, window, uniqueness --------------------------------
SELECT COUNT(*) AS orders,
       MIN(order_purchase_timestamp) AS first_order,
       MAX(order_purchase_timestamp) AS last_order,
       COUNT(DISTINCT order_id) AS unique_orders
FROM orders_fact;

-- 1. Revenue, orders and AOV (delivered + approved orders only) -----------
SELECT ROUND(SUM(gmv), 2)              AS gmv_brl,
       COUNT(*)                        AS valid_orders,
       ROUND(AVG(gmv), 2)              AS aov_brl,
       ROUND(AVG(review_score), 2)     AS avg_review
FROM orders_fact
WHERE is_valid_order = 1;

-- 2. Monthly revenue and order count -------------------------------------
SELECT strftime('%Y-%m', order_purchase_timestamp) AS month,
       ROUND(SUM(gmv), 2)   AS gmv_brl,
       COUNT(*)             AS orders
FROM orders_fact
WHERE is_valid_order = 1
GROUP BY 1
ORDER BY 1;

-- 3. On-time performance -------------------------------------------------
SELECT ROUND(100.0 * SUM(CASE WHEN is_late = 1 THEN 1 ELSE 0 END) / COUNT(*), 2) AS late_pct,
       ROUND(AVG(delivery_days), 2)      AS avg_delivery_days,
       ROUND(AVG(promised_days), 2)      AS avg_promised_days
FROM orders_fact
WHERE delivered = 1;

-- 4. Review score by delivery outcome (the core finding) -----------------
SELECT CASE WHEN delay_days <= 0 THEN 'early_or_on_time'
            WHEN delay_days BETWEEN 1 AND 7 THEN 'late_1_7'
            ELSE 'late_8_plus' END AS bucket,
       COUNT(*)                     AS orders,
       ROUND(AVG(review_score), 2)  AS avg_review,
       ROUND(100.0 * SUM(CASE WHEN review_score <= 2 THEN 1 ELSE 0 END) / COUNT(*), 1) AS pct_1_2_stars
FROM orders_fact
WHERE delivered = 1 AND review_score IS NOT NULL
GROUP BY 1
ORDER BY 1;

-- 5. State-level revenue, lateness and delivery time ---------------------
SELECT customer_state,
       ROUND(SUM(gmv), 2) AS gmv_brl,
       COUNT(*)           AS orders,
       ROUND(100.0 * SUM(CASE WHEN is_late = 1 THEN 1 ELSE 0 END) / COUNT(*), 2) AS late_pct,
       ROUND(AVG(delivery_days), 1) AS avg_delivery_days
FROM orders_fact
WHERE is_valid_order = 1
GROUP BY 1
HAVING COUNT(*) >= 100
ORDER BY gmv_brl DESC;

-- 6. Repeat customers ----------------------------------------------------
WITH per_customer AS (
  SELECT customer_unique_id, COUNT(*) AS n_orders, SUM(gmv) AS revenue
  FROM orders_fact WHERE is_valid_order = 1
  GROUP BY 1
)
SELECT COUNT(*) AS customers,
       SUM(CASE WHEN n_orders > 1 THEN 1 ELSE 0 END) AS repeat_customers,
       ROUND(100.0 * SUM(CASE WHEN n_orders > 1 THEN 1 ELSE 0 END) / COUNT(*), 2) AS repeat_pct
FROM per_customer;

-- 7. Payment mix and installment behaviour -------------------------------
SELECT payment_type,
       ROUND(SUM(gmv), 2) AS gmv_brl,
       ROUND(100.0 * SUM(gmv) / (SELECT SUM(gmv) FROM orders_fact WHERE is_valid_order = 1), 2) AS gmv_share_pct
FROM orders_fact WHERE is_valid_order = 1
GROUP BY 1 ORDER BY gmv_brl DESC;

SELECT CASE WHEN installments <= 1 THEN '1'
            WHEN installments <= 3 THEN '2-3'
            WHEN installments <= 6 THEN '4-6'
            WHEN installments <= 12 THEN '7-12'
            ELSE '13+' END AS plan,
       COUNT(*) AS orders,
       ROUND(AVG(gmv), 2) AS aov_brl
FROM orders_fact WHERE is_valid_order = 1
GROUP BY 1 ORDER BY MIN(installments);

-- 8. Category and seller concentration -----------------------------------
SELECT product_category_en,
       ROUND(SUM(gmv), 2) AS gmv_brl,
       COUNT(*) AS orders
FROM orders_fact WHERE is_valid_order = 1
GROUP BY 1 ORDER BY gmv_brl DESC LIMIT 10;

WITH s AS (
  SELECT seller_id, SUM(gmv) AS revenue FROM orders_fact
  WHERE is_valid_order = 1 GROUP BY 1
), ranked AS (
  SELECT revenue, NTILE(10) OVER (ORDER BY revenue DESC) AS decile FROM s
)
SELECT ROUND(100.0 * SUM(CASE WHEN decile = 1 THEN revenue END) / SUM(revenue), 1) AS top10pct_seller_share
FROM ranked;
