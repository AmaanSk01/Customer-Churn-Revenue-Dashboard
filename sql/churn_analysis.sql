-- Customer Churn + Revenue Dashboard — SQL analysis
-- Table: customers (from customers_cleaned.csv)
-- Written in standard SQL; tested in SQLite.

-- 1. Overall churn rate
SELECT COUNT(*) AS total_customers,
                  SUM(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END) AS churned_customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers;

-- 2. Churn rate by plan
SELECT plan, COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct,
                  ROUND(SUM(monthly_charge), 0) AS monthly_revenue
           FROM customers GROUP BY plan ORDER BY churn_rate_pct DESC;

-- 3. Churn rate by city
SELECT city, COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers GROUP BY city ORDER BY churn_rate_pct DESC;

-- 4. Monthly revenue lost due to churn
SELECT ROUND(SUM(monthly_charge), 0) AS monthly_revenue_lost,
                  ROUND(SUM(monthly_charge) * 12, 0) AS annual_revenue_lost,
                  COUNT(*) AS churned_customers
           FROM customers WHERE churn = 'Yes';

-- 5. High-value customers at risk (active, high charge, warning signs)
SELECT customer_id, city, plan, monthly_charge, tenure_months,
                  support_calls, payment_delay_days
           FROM customers
           WHERE churn = 'No' AND monthly_charge >= 900
             AND (support_calls >= 3 OR payment_delay_days >= 10)
           ORDER BY monthly_charge DESC LIMIT 20;

-- 6. Top churn reasons
SELECT churn_reason, COUNT(*) AS customers,
                  ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM customers WHERE churn = 'Yes'), 1) AS pct_of_churn
           FROM customers WHERE churn = 'Yes'
           GROUP BY churn_reason ORDER BY customers DESC;

-- 7. Churn by contract type
SELECT contract_type, COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers GROUP BY contract_type ORDER BY churn_rate_pct DESC;

-- 8. Churn by tenure group
SELECT CASE WHEN tenure_months <= 6 THEN '0-6 months'
                       WHEN tenure_months <= 12 THEN '7-12 months'
                       WHEN tenure_months <= 24 THEN '13-24 months'
                       ELSE '24+ months' END AS tenure_group,
                  COUNT(*) AS customers,
                  ROUND(100.0 * AVG(CASE WHEN churn = 'Yes' THEN 1 ELSE 0 END), 2) AS churn_rate_pct
           FROM customers GROUP BY tenure_group ORDER BY churn_rate_pct DESC;

