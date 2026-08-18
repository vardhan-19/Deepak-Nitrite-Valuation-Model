-- =============================================================================
-- Query 05: Peer Ratio & Capex Credit Stress Screening (RANK() & CASE)
-- Purpose: Benchmark Deepak Nitrite (FY26 actual + Base/Bear capex peak)
--          against Aarti Industries and Vinati Organics on credit & returns.
-- =============================================================================

WITH peer_and_stress AS (
    -- Actual FY26 consolidated benchmarks across all 3 Indian chemical peers
    SELECT
        company                                                              AS profile,
        'FY26 Actual'                                                        AS period_label,
        ROUND(ebitda_cr * 100.0 / revenue_cr, 2)                             AS ebitda_margin_pct,
        ROUND(ebit_cr * 100.0 / (shareholders_equity_cr + total_debt_cr), 2) AS roce_pct,
        CASE
            WHEN ABS((total_debt_cr - cash_equivalents_cr) * 1.0 / ebitda_cr) < 0.005 THEN 0.00
            ELSE ROUND((total_debt_cr - cash_equivalents_cr) * 1.0 / ebitda_cr, 2)
        END                                                                  AS net_debt_to_ebitda,
        CASE
            WHEN interest_cr = 0 THEN 99.9
            ELSE ROUND(ebit_cr * 1.0 / interest_cr, 2)
        END                                                                  AS interest_coverage_x,
        ROUND(enterprise_value_cr * 1.0 / ebitda_cr, 2)                      AS ev_to_ebitda
    FROM annual_financials
    WHERE fiscal_year = 'FY26'

    UNION ALL

    -- Deepak Nitrite Base Case Peak Leverage (FY29E)
    SELECT
        'Deepak Nitrite (Base Peak)'                                         AS profile,
        fiscal_year                                                          AS period_label,
        ROUND(ebitda_margin_pct, 2)                                          AS ebitda_margin_pct,
        ROUND(roce_pct, 2)                                                   AS roce_pct,
        ROUND(net_debt_to_ebitda, 2)                                         AS net_debt_to_ebitda,
        ROUND(interest_coverage, 2)                                          AS interest_coverage_x,
        NULL                                                                 AS ev_to_ebitda
    FROM scenario_projections
    WHERE scenario = 'Base' AND fiscal_year = 'FY29E'

    UNION ALL

    -- Deepak Nitrite Bear Case Peak Leverage (FY30E)
    SELECT
        'Deepak Nitrite (Bear Stress)'                                       AS profile,
        fiscal_year                                                          AS period_label,
        ROUND(ebitda_margin_pct, 2)                                          AS ebitda_margin_pct,
        ROUND(roce_pct, 2)                                                   AS roce_pct,
        ROUND(net_debt_to_ebitda, 2)                                         AS net_debt_to_ebitda,
        ROUND(interest_coverage, 2)                                          AS interest_coverage_x,
        NULL                                                                 AS ev_to_ebitda
    FROM scenario_projections
    WHERE scenario = 'Bear' AND fiscal_year = 'FY30E'
)
SELECT
    profile,
    period_label,
    ebitda_margin_pct,
    roce_pct,
    net_debt_to_ebitda,
    CASE WHEN interest_coverage_x >= 99 THEN 'Debt-Free' ELSE CAST(interest_coverage_x AS TEXT) || 'x' END AS interest_coverage,
    ev_to_ebitda,
    RANK() OVER (ORDER BY net_debt_to_ebitda ASC)                            AS leverage_safety_rank,
    CASE
        WHEN net_debt_to_ebitda > 4.0 OR interest_coverage_x < 1.5 THEN 'HIGH RISK'
        WHEN net_debt_to_ebitda > 2.5 OR interest_coverage_x < 3.0 THEN 'WATCH'
        ELSE 'HEALTHY'
    END                                                                      AS credit_risk_tier
FROM peer_and_stress
ORDER BY leverage_safety_rank;
