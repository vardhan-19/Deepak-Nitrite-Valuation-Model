# Deepak Nitrite Ltd. (NSE: DEEPAKNTR) — Financial, Credit & Operational Analysis

Financial modeling, credit stress testing, and peer benchmarking of **Deepak Nitrite Limited**, built from Consolidated Annual Reports (FY23–FY25), Screener.in historicals (FY21–FY26), and EIA Brent Crude series. The analysis connects chemical plant utilization and greenfield capex execution directly to margins, returns on capital, and balance-sheet leverage.

## Overview & Key Findings

1. **Capacity Utilization & Capex Cycle:** Per the FY25 Annual Report (p. 139), Deepak Nitrite operated its 345 KTPA Phenol plant above 165% utilization (Cumene 172%, IPA 134%) via debottlenecking. High plant utilization pushed Asset Turnover to 1.55x and ROCE to 39.1% in FY22 before physical capacity constraints required a greenfield capex expansion (INR 7,875 Cr modeled 5-year spend), lifting Capital Work-in-Progress (CWIP) from INR 220 Cr (FY21) to INR 1,828 Cr (FY26) and temporarily pulling ROCE down to 10.2%.
2. **Crude Prices vs. Chemical Spreads:** Between FY21 and FY23, Brent Crude climbed from $44 to $96/bbl as EBITDA margin declined from 28.7% to 16.2%. Even after crude eased to $79/bbl by FY25, EBITDA margin fell further to 13.2% (12.5% in FY26) due to Chinese oversupply and compressed chemical spreads—motivating downstream integration into 165 KTPA Polycarbonate and a 15-year Petronet LNG propylene/hydrogen supply agreement.
3. **Segment Divergence (AR Note 42):** Advanced Intermediates (~45% standalone export mix) experienced EBIT margin compression from 18.3% (FY23) to 7.0% (FY25), while domestic-focused Phenolics (~4% exports) expanded EBIT margin from 12.0% to 13.5% on operating scale.
4. **Credit Stress & Peer Benchmarking:** Under the modeled capex cycle, Base Case leverage peaks at **3.59x Net Debt/EBITDA** (2.37x interest coverage in FY29E), while a Bear scenario (11.5% margin + 12-month commissioning delay) stresses leverage to **7.50x** (0.52x interest coverage in FY30E). Peer comparison places Deepak Nitrite between **Vinati Organics** (29.4% EBITDA margin, debt-free, 17.2% ROCE) and **Aarti Industries** (14.1% margin, 4.08x Net Debt/EBITDA, 6.4% ROCE).

## Summary Metrics

| Area | Metric / Output | Note |
| :--- | :--- | :--- |
| **Data Reconciliation** | FY26 EBITDA INR 987 Cr -> EBIT INR 762 Cr; FY25 Debt INR 1,267.01 Cr (incl. Ind AS 116 leases); audited FY25 AR cash across all 3 peers | Eliminated D&A double-counting on Screener "Operating Profit" and replaced cash proxies with primary AR figures |
| **Margins & Returns** | EBITDA Margin 28.7% -> 12.5%; ROCE 39.1% -> 10.2%; ROE 33.1% -> 9.4% | CWIP reached 35.9% of net plant assets in FY26 ahead of commissioning |
| **Working Capital** | Cash Conversion Cycle 64.0 -> 80.4 days (FY21–FY26) | Payable days tightened (73.3 -> 27.6 days) while receivable days stayed near 59 days |
| **Capex Credit Stress** | Base Peak: 3.59x Net Debt/EBITDA, 2.37x ICR (FY29E) \| Bear Peak: 7.50x ND/EBITDA, 0.52x ICR (FY30E) | Base case stays manageable; commissioning delays drive sharp coverage compression |
| **Valuation Cross-Check** | EV/EBITDA Comps: INR 1,363–1,410 \| Exit-Multiple DCF (15x FY31E): INR 1,409 \| Gordon DCF: INR 404 \| CMP: INR 1,662 | 5-year Gordon DCF penalizes front-loaded capex (-INR 1,933 Cr explicit UFCF PV); Exit Multiple aligns with peer comps |

## Repository Structure

```
Deepak-Nitrite-Valuation-Model/
├── model/
│   ├── Deepak_Nitrite_Valuation_Model.xlsx   # 9-tab 3-statement, ratio, credit & valuation model
│   └── README.md                             # Workbook structure and usage notes
├── deliverables/
│   ├── Executive_Summary_Note.pdf            # 2-page summary note
│   ├── Executive_Summary_Note.tex            # LaTeX source
│   ├── Reconciliation_Summary.md             # Annual Report vs. Screener.in audit notes
│   └── Football_Field_Chart.png              # Valuation range summary chart
├── sql/
│   ├── deepak_financial_analysis.db          # 4-table SQLite database
│   ├── query_results.txt                     # Saved output from all 5 queries
│   └── queries/                              # 5 analytical SQL scripts
├── tableau/
│   ├── data/                                 # 7 CSV extracts for dashboard panels
│   └── preview_charts/                       # 5 static 300 DPI panel previews
├── data/
│   └── processed_summaries/                  # Extracted financial & operational summaries
├── scripts/
│   ├── update_excel_model.py                 # Rebuilds Financial_Ratios & DCF cross-check via COM
│   └── build_sql_and_tableau_exports.py      # Syncs SQLite DB, SQL outputs, CSVs & charts from Excel
└── requirements.txt
```

## Components

### 1. Excel Workbook (`model/Deepak_Nitrite_Valuation_Model.xlsx`)
Nine linked tabs with a `0.00` balance-sheet tie-out across **Base, Bull, and Bear** scenarios (`Assumptions!B113`): `Assumptions`, `Revenue_Buildup`, `Income_Statement`, `Balance_Sheet`, `Cash_Flow`, `Financial_Ratios`, `DCF`, `Comps`, and `Sensitivity`. See [model/README.md](model/README.md) for tab details.

### 2. SQLite Database & Queries (`sql/`)
Four normalized tables (`annual_financials`, `segment_performance`, `macro_and_capacity`, `scenario_projections`) paired with five analytical queries in `sql/queries/`:
1. `01_dupont_roe_roce_trend.sql` — ROE, ROCE, and CWIP share of plant assets (FY21–FY26)
2. `02_yoy_margin_vs_brent.sql` — YoY revenue growth and EBITDA margin changes vs. Brent Crude
3. `03_working_capital_ccc.sql` — DSO, DIO, DPO, and Cash Conversion Cycle trend
4. `04_segment_profitability_capex.sql` — AR Note 42 Advanced Intermediates vs. Phenolics performance
5. `05_peer_ratio_stress_screening.sql` — Peer leverage and coverage screening across Vinati, Deepak, and Aarti

### 3. Tableau Data Extracts & Previews (`tableau/`)
Seven CSV datasets in `tableau/data/` and five high-resolution preview charts in `tableau/preview_charts/` covering macro/margin cycles, segment mix & CWIP vs. ROCE, three-peer credit comparison, and Base/Bull/Bear stress trajectories.

![Valuation & Credit Overview](deliverables/Football_Field_Chart.png)

### 4. Source Data & Reconciliation (`data/processed_summaries/`, `deliverables/Reconciliation_Summary.md`)
Primary filings (FY23–FY25 Consolidated Annual Reports for Deepak Nitrite, Aarti Industries, and Vinati Organics) were obtained from BSE/company investor relations portals and cross-checked against Screener.in. Raw PDF filings are excluded via `.gitignore` to keep the repository lightweight; extracted numerical summaries and reconciliation notes are included.

## Reproducing Outputs Locally

```bash
pip install -r requirements.txt
python scripts/update_excel_model.py
python scripts/build_sql_and_tableau_exports.py
```

*Note: Excel recalculation scripts use Windows COM (`pywin32`) with Microsoft Excel installed.*

---
**Author:** Harshvardhan Upadhyaya | B.Tech Chemical Engineering, MNIT Jaipur  
*Independent academic analysis using public filings; not investment advice.*
