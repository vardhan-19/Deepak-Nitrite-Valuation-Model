# Excel Financial Model — `Deepak_Nitrite_Valuation_Model.xlsx`

Nine-tab financial model of **Deepak Nitrite Limited (NSE: DEEPAKNTR)** covering FY21–FY26 historicals and FY27E–FY31E projections under **Base, Bull, and Bear** scenarios.

## Tab Architecture

| # | Tab Name | Purpose |
| :-: | :--- | :--- |
| 1 | `Assumptions` | Historical data (FY21–FY26), operating/capex drivers, and Scenario Switch (`B113`: `Base` / `Bull` / `Bear`). |
| 2 | `Revenue_Buildup` | Bottom-up revenue from plant capacity (KTPA/MTPA), utilization %, and realizations across AI, Phenolics, and Dahej Polycarbonate. |
| 3 | `Income_Statement` | Consolidated P&L (standardized Pre-D&A EBITDA → EBIT → PAT) plus live INR/USD FX sensitivity table (`A38:G45`). |
| 4 | `Balance_Sheet` | Fixed asset & CWIP roll-forward, automated ₹150 Cr cash-floor Revolver sweep, `0.00` balance check (`H48:M48`), and Credit Monitor. |
| 5 | `Cash_Flow` | Operating (CFO), Investing (CFI), Financing (CFF), and Unlevered Free Cash Flow (UFCF). |
| 6 | `Financial_Ratios` | Full FY21–FY31E Profitability, Working Capital Days (DSO/DIO/DPO/CCC), DuPont ROE, ROCE, Leverage/Coverage, and 3-Peer FY26 Comparison. |
| 7 | `DCF` | CAPM WACC (`12.74%`), Gordon Growth DCF (`₹404`), and EV/EBITDA Exit Multiple cross-check (`12x/15x/18x` → `₹1,078 / ₹1,409 / ₹1,741`). |
| 8 | `Comps` | Trading multiples (EV/EBITDA, EV/Revenue, P/E) vs. Aarti Industries and Vinati Organics using audited FY25 AR cash. |
| 9 | `Sensitivity` | Live 12×7 WACC (`10%–15%`) vs. Terminal Growth (`3%–6%`) valuation grid (`₹156–₹1,276`). |

## How to Use
1. Open `Deepak_Nitrite_Valuation_Model.xlsx` in Microsoft Excel (Iterative Calculation is pre-enabled for the Interest ↔ Revolver sweep loop).
2. Change cell `Assumptions!B113` between `Base`, `Bull`, and `Bear` to observe real-time shifts across the 3 statements, `Financial_Ratios`, and `DCF`.
3. Verify `Balance_Sheet!H49:M49` reads `BALANCED` (`0.00` difference) in every scenario.
