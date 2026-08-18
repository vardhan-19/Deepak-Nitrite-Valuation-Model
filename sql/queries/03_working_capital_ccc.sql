-- =============================================================================
-- Query 03: Working Capital Days & Cash Conversion Cycle (FY21–FY26)
-- Purpose: Measure liquidity tied up in operating working capital via
--          DSO (Receivables), DIO (Inventory), DPO (Payables), and CCC.
-- =============================================================================

WITH wc_days AS (
    SELECT
        fiscal_year,
        revenue_cr,
        opex_ex_da_cr,
        (trade_receivables_cr * 365.0 / revenue_cr)    AS receivable_days,
        (inventory_cr * 365.0 / opex_ex_da_cr)         AS inventory_days,
        (trade_payables_cr * 365.0 / opex_ex_da_cr)    AS payable_days
    FROM annual_financials
    WHERE company = 'Deepak Nitrite'
)
SELECT
    fiscal_year,
    ROUND(receivable_days, 1)                                                AS dso_days,
    ROUND(inventory_days, 1)                                                 AS dio_days,
    ROUND(payable_days, 1)                                                   AS dpo_days,
    ROUND(receivable_days + inventory_days - payable_days, 1)                AS cash_conversion_cycle_days,
    ROUND(
        (receivable_days + inventory_days - payable_days)
        - LAG(receivable_days + inventory_days - payable_days) OVER (ORDER BY fiscal_year),
        1
    )                                                                        AS yoy_ccc_change_days
FROM wc_days
ORDER BY fiscal_year;
