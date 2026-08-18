-- =============================================================================
-- Query 02: YoY Revenue & EBITDA Margin vs. Brent Crude (FY21–FY26)
-- Purpose: Use LAG() window functions to track margin compression against
--          Brent Crude, highlighting post-FY23 China spread compression.
-- =============================================================================

WITH margins AS (
    SELECT
        f.fiscal_year,
        f.revenue_cr,
        f.ebitda_cr,
        (f.ebitda_cr * 100.0 / f.revenue_cr) AS ebitda_margin_pct,
        m.brent_crude_usd_bbl,
        m.phenol_utilization_pct,
        m.macro_driver_note
    FROM annual_financials f
    LEFT JOIN macro_and_capacity m
        ON f.fiscal_year = m.fiscal_year
    WHERE f.company = 'Deepak Nitrite'
)
SELECT
    fiscal_year,
    ROUND(revenue_cr, 0)                                                     AS revenue_cr,
    ROUND(
        (revenue_cr - LAG(revenue_cr) OVER (ORDER BY fiscal_year)) * 100.0
        / LAG(revenue_cr) OVER (ORDER BY fiscal_year),
        1
    )                                                                        AS yoy_revenue_growth_pct,
    ROUND(ebitda_margin_pct, 2)                                              AS ebitda_margin_pct,
    ROUND(
        (ebitda_margin_pct - LAG(ebitda_margin_pct) OVER (ORDER BY fiscal_year)) * 100.0,
        0
    )                                                                        AS yoy_margin_change_bps,
    brent_crude_usd_bbl,
    phenol_utilization_pct,
    macro_driver_note
FROM margins
ORDER BY fiscal_year;
