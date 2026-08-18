-- =============================================================================
-- Query 01: DuPont ROE & ROCE Trend (FY21–FY26) — Deepak Nitrite Consolidated
-- Purpose: Connect Chemical Engineering debottlenecking (high Asset Turnover)
--          and the greenfield capex wave (rising CWIP) to ROE and ROCE.
-- =============================================================================

SELECT
    fiscal_year,
    ROUND(revenue_cr, 0)                                                     AS revenue_cr,
    ROUND(pat_cr * 100.0 / revenue_cr, 2)                                    AS net_margin_pct,
    ROUND(revenue_cr / total_assets_cr, 2)                                   AS asset_turnover_x,
    ROUND(total_assets_cr / shareholders_equity_cr, 2)                       AS equity_multiplier_x,
    ROUND(
        (pat_cr * 1.0 / revenue_cr)
        * (revenue_cr * 1.0 / total_assets_cr)
        * (total_assets_cr * 1.0 / shareholders_equity_cr) * 100.0,
        2
    )                                                                        AS dupont_roe_pct,
    ROUND(ebit_cr * 100.0 / (shareholders_equity_cr + total_debt_cr), 2)     AS roce_pct,
    ROUND(cwip_cr, 0)                                                        AS cwip_cr,
    ROUND(cwip_cr * 100.0 / (net_fixed_assets_cr + cwip_cr), 1)              AS cwip_share_of_plant_pct
FROM annual_financials
WHERE company = 'Deepak Nitrite'
ORDER BY fiscal_year;
