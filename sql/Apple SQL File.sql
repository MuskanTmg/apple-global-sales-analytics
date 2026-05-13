-- Apple Global Sales Analytics Project
-- Dataset: Simulated Apple global retail sales dataset
-- Tools: SQL Server + Power BI
-- Purpose: Clean imported sales data, create an analytics-ready SQL view, and validate KPI logic.

------------------------------------------------------------
-- 1. Confirm CSV import was successful
------------------------------------------------------------

SELECT COUNT(*) AS TotalRows
FROM dbo.SalesRaw;

SELECT TOP 5 *
FROM dbo.SalesRaw;


------------------------------------------------------------
-- 2. Check missing FX rate values
-- During import, some fx_rate_to_usd values were blank/null.
-- This check confirms how many rows have missing FX rates.
------------------------------------------------------------

SELECT COUNT(*) AS MissingFX
FROM dbo.SalesRaw
WHERE fx_rate_to_usd IS NULL;


------------------------------------------------------------
-- 3. Inspect table structure and data types
-- This helps confirm how SQL Server interpreted the imported CSV columns.
------------------------------------------------------------

EXEC sp_help 'dbo.SalesRaw';


------------------------------------------------------------
-- 4. Inspect schema using SQL Server system catalog views
-- sys.columns = column metadata such as name, order, length, and NULL settings
-- sys.types = readable SQL data type names
-- Purpose: identify columns that need cleaning/casting before Power BI reporting
------------------------------------------------------------

SELECT
    c.column_id,
    c.name        AS ColumnName,
    t.name        AS DataType,
    c.max_length  AS MaxLengthBytes,
    c.is_nullable AS AllowsNulls
FROM sys.columns c
JOIN sys.types t
    ON c.user_type_id = t.user_type_id
WHERE c.object_id = OBJECT_ID('dbo.SalesRaw')
ORDER BY c.column_id;


------------------------------------------------------------
-- 5. Check discount percentage values
-- Values are whole-number percentages such as 0, 5, 10, 15.
-- Therefore, discount_pct must be divided by 100 to become a usable rate.
------------------------------------------------------------

SELECT DISTINCT discount_pct
FROM dbo.SalesRaw
ORDER BY discount_pct;


------------------------------------------------------------
-- 6. Data profiling checks for sale_id and month
-- Initial conversion attempts showed sale_id and month could not be directly converted to integers.
-- These queries helped identify why:
-- sale_id is formatted like APPL-00000001
-- month is stored as names like January, February, etc.
------------------------------------------------------------

SELECT TOP 20 sale_id
FROM dbo.SalesRaw
WHERE TRY_CONVERT(int, sale_id) IS NULL
  AND sale_id IS NOT NULL
ORDER BY sale_id;

SELECT DISTINCT [month]
FROM dbo.SalesRaw
ORDER BY [month];


------------------------------------------------------------
-- 7. Create clean analytics view for Power BI
-- This view preserves the raw table while creating clean, reporting-ready fields.
------------------------------------------------------------
GO
CREATE OR ALTER VIEW dbo.vSalesClean AS
SELECT
    -- Keep original formatted sale ID for traceability
    sale_id,

    -- Extract numeric portion of sale_id for sorting/analysis
    TRY_CONVERT(int, REPLACE(sale_id, 'APPL-', '')) AS sale_id_num,

    -- Date/time fields
    sale_date,
    TRY_CONVERT(int, [year]) AS [year],
    TRY_CONVERT(int, quarter) AS [quarter],

    -- Keep month name for display
    [month] AS month_name,

    -- Convert month name to month number for chronological sorting in SQL and Power BI
    CASE [month]
        WHEN 'January' THEN 1
        WHEN 'February' THEN 2
        WHEN 'March' THEN 3
        WHEN 'April' THEN 4
        WHEN 'May' THEN 5
        WHEN 'June' THEN 6
        WHEN 'July' THEN 7
        WHEN 'August' THEN 8
        WHEN 'September' THEN 9
        WHEN 'October' THEN 10
        WHEN 'November' THEN 11
        WHEN 'December' THEN 12
        ELSE NULL
    END AS month_num,

    -- Dimension fields used for slicing/filtering
    country,
    region,
    city,
    product_name,
    category,
    storage,
    color,
    sales_channel,
    payment_method,
    customer_segment,
    customer_age_group,
    previous_device_os,
    return_status,

    -- Numeric measures
    TRY_CONVERT(decimal(18,2), unit_price_usd) AS unit_price_usd,
    TRY_CONVERT(int, units_sold) AS units_sold,

    -- Convert whole-number discount percentage into decimal rate
    TRY_CONVERT(decimal(6,4), discount_pct) / 100.0 AS discount_rate,

    -- Calculate discounted unit price
    TRY_CONVERT(decimal(18,2), unit_price_usd) *
        (1 - (TRY_CONVERT(decimal(6,4), discount_pct) / 100.0)) AS calc_discounted_unit_price_usd,

    -- Currency and revenue fields
    currency,
    TRY_CONVERT(decimal(18,6), fx_rate_to_usd) AS fx_rate_to_usd,
    TRY_CONVERT(decimal(18,2), revenue_local_currency) AS revenue_local_currency,
    TRY_CONVERT(decimal(18,2), revenue_usd) AS revenue_usd,

    -- Best available USD revenue:
    -- 1. Use revenue_usd if available
    -- 2. Otherwise calculate revenue_local_currency * fx_rate_to_usd when both values exist
    COALESCE(
        TRY_CONVERT(decimal(18,2), revenue_usd),
        CASE
            WHEN TRY_CONVERT(decimal(18,2), revenue_local_currency) IS NOT NULL
             AND TRY_CONVERT(decimal(18,6), fx_rate_to_usd) IS NOT NULL
            THEN TRY_CONVERT(decimal(18,2), revenue_local_currency) * TRY_CONVERT(decimal(18,6), fx_rate_to_usd)
            ELSE NULL
        END
    ) AS calc_revenue_usd,

    -- Data quality flag for rows missing FX rate
    CASE
        WHEN currency <> 'USD' AND fx_rate_to_usd IS NULL THEN 1
        ELSE 0
    END AS is_missing_fx,

    -- Return flag for return-rate calculations
    CASE
        WHEN return_status IN ('Returned', 'Yes', 'Y') THEN 1
        ELSE 0
    END AS is_returned,

    TRY_CONVERT(decimal(3,2), customer_rating) AS customer_rating

FROM dbo.SalesRaw;
GO


------------------------------------------------------------
-- 8. Validate clean view
------------------------------------------------------------

SELECT TOP 10 *
FROM dbo.vSalesClean;

SELECT TOP 10
    sale_id,
    sale_id_num,
    month_name,
    month_num,
    sale_date
FROM dbo.vSalesClean
ORDER BY sale_id_num;


------------------------------------------------------------
-- 9. KPI validation queries
-- These queries were used to validate business metrics before building them in Power BI.
------------------------------------------------------------

-- Total revenue
SELECT
    SUM(calc_revenue_usd) AS total_revenue_usd
FROM dbo.vSalesClean
WHERE calc_revenue_usd IS NOT NULL;


-- Date range of dataset
SELECT
    MIN(sale_date) AS min_date,
    MAX(sale_date) AS max_date,
    COUNT(DISTINCT [year]) AS num_years
FROM dbo.vSalesClean;


-- Years included in dataset
SELECT DISTINCT [year]
FROM dbo.vSalesClean
ORDER BY [year];


-- Revenue by year
SELECT
    [year],
    SUM(calc_revenue_usd) AS revenue_usd
FROM dbo.vSalesClean
WHERE calc_revenue_usd IS NOT NULL
GROUP BY [year]
ORDER BY [year];


-- Revenue by month and year
SELECT
    [year],
    month_name,
    month_num,
    SUM(calc_revenue_usd) AS revenue_usd
FROM dbo.vSalesClean
WHERE calc_revenue_usd IS NOT NULL
GROUP BY [year], month_name, month_num
ORDER BY [year], month_num;


-- Revenue by product category
SELECT
    category,
    SUM(calc_revenue_usd) AS revenue_usd
FROM dbo.vSalesClean
WHERE calc_revenue_usd IS NOT NULL
GROUP BY category
ORDER BY revenue_usd DESC;


-- Revenue by sales channel
SELECT
    sales_channel,
    SUM(calc_revenue_usd) AS revenue_usd
FROM dbo.vSalesClean
WHERE calc_revenue_usd IS NOT NULL
GROUP BY sales_channel
ORDER BY revenue_usd DESC;


-- Revenue by customer segment
SELECT
    customer_segment,
    SUM(calc_revenue_usd) AS revenue_usd
FROM dbo.vSalesClean
WHERE calc_revenue_usd IS NOT NULL
GROUP BY customer_segment
ORDER BY revenue_usd DESC;


-- Return rate by category
SELECT
    category,
    COUNT(*) AS total_orders,
    SUM(is_returned) AS total_returns,
    CAST(SUM(is_returned) AS decimal(10,4)) / COUNT(*) AS return_rate
FROM dbo.vSalesClean
GROUP BY category
ORDER BY return_rate DESC;