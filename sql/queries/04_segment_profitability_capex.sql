-- =============================================================================
-- Query 04: Segment Profitability & Capex Intensity (AR Note 42, FY23–FY25)
-- Purpose: Compare Advanced Intermediates (higher exports, specialty mix)
--          against Phenolics (96% domestic, commodity-spread driven).
-- =============================================================================

WITH year_totals AS (
    SELECT
        fiscal_year,
        SUM(revenue_cr) AS gross_segment_revenue_cr
    FROM segment_performance
    GROUP BY fiscal_year
)
SELECT
    s.fiscal_year,
    s.segment,
    ROUND(s.revenue_cr, 1)                                                   AS segment_revenue_cr,
    ROUND(s.revenue_cr * 100.0 / t.gross_segment_revenue_cr, 1)              AS revenue_share_pct,
    ROUND(s.ebit_cr, 1)                                                      AS segment_ebit_cr,
    ROUND(s.ebit_cr * 100.0 / s.revenue_cr, 2)                               AS ebit_margin_pct,
    ROUND((s.ebit_cr + s.depreciation_cr) * 100.0 / s.revenue_cr, 2)         AS approx_ebitda_margin_pct,
    ROUND(s.capex_cr, 1)                                                     AS segment_capex_cr,
    ROUND(s.capex_cr * 100.0 / s.revenue_cr, 2)                              AS capex_intensity_pct,
    s.export_share_pct
FROM segment_performance s
JOIN year_totals t
    ON s.fiscal_year = t.fiscal_year
ORDER BY s.fiscal_year, s.segment;
