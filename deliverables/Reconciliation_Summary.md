# Data Reconciliation Notes — Annual Reports vs. Screener.in

Summary of reconciliation checks performed between Screener.in extracts and audited Consolidated Annual Reports (FY23–FY25) for Deepak Nitrite, Aarti Industries, and Vinati Organics prior to building the 3-statement model, financial ratios, and SQL database.

---

## 1. Pre-D&A EBITDA vs. EBIT (Eliminating D&A Double-Counting)
- **What we found:** Screener.in's Profit & Loss row labeled **"Operating Profit"** is actually **Pre-D&A EBITDA** (`Revenue − Operating Expenses excl. D&A`), *not* EBIT.
- **Proof (FY25 & FY26):**
  - **FY25:** Screener Operating Profit `₹1,095 Cr` − Depreciation `₹195 Cr` = **EBIT `₹900 Cr`**. Check: `900 − Interest 31 + Other Income 84 = ₹953 Cr PBT` (exact match).
  - **FY26:** Screener Operating Profit `₹987 Cr` − Depreciation `₹225 Cr` = **EBIT `₹762 Cr`**. Check: `762 − Interest 49 + Other Income 44 = ₹757 Cr PBT` (exact match).
- **Impact:** Standardizing EBITDA (Pre-D&A) across Deepak Nitrite (`12.51%`), Aarti Industries (`14.08%`), and Vinati Organics (`29.37%`) prevented a ~250–350 bps margin distortion and kept EV/EBITDA multiples apples-to-apples.

## 2. Ind AS 116 Lease Liabilities Inside Total Borrowings
- **What we found:** Screener.in's **Borrowings** line includes Ind AS 116 lease liabilities alongside term loans and short-term borrowings.
- **Proof (Deepak Nitrite FY25 Annual Report, p. 363):**
  - Long-Term Borrowings: `₹1,025.71 Cr`
  - Short-Term Borrowings: `₹144.82 Cr`
  - Non-Current + Current Lease Liabilities: `₹88.60 Cr + ₹7.88 Cr = ₹96.48 Cr`
  - **Sum:** `₹1,267.01 Cr` — matching Screener's `₹1,267 Cr` exactly.
- **Impact:** Using Total Debt inclusive of leases across all leverage ratios (`Net Debt / EBITDA`, `Debt / Equity`, and Enterprise Value) ensures consistent credit risk treatment.

## 3. Audited Annual Report Cash for Enterprise Value (Zero Proxies)
- **What we found:** Screener.in's main Balance Sheet aggregates Cash & Cash Equivalents inside "Other Assets." Using rough balance-sheet proxies distorts Net Debt and EV/EBITDA.
- **Verified Audited FY25 Consolidated Cash & Cash Equivalents:**
  - **Deepak Nitrite:** `₹179.41 Cr` (*FY25 Annual Report, p. 363*)
  - **Aarti Industries:** `₹199.39 Cr` (*FY25 Integrated Annual Report, p. 190*)
  - **Vinati Organics:** `₹0.49 Cr` (*FY25 Annual Report, p. 182*; debt-free company)
- **Impact:** All Enterprise Value, Net Debt/EBITDA, and Trading Comps multiples reflect primary audited cash balances rather than estimates.

## 4. Segment & Export Footnote Verification (AR Note 42)
- Verified that Deepak Nitrite reports **2 Ind AS 108 segments** (Advanced Intermediates and Phenolics) totaling `₹8,332.41 Cr` gross revenue (`₹8,281.93 Cr` net of `₹50.48 Cr` inter-segment eliminations in FY25, *AR Note 42, p. 413*) — matching consolidated P&L revenue exactly.
- Verified **consolidated export share = 16.4%** in FY25 (`₹1,359.23 Cr / ₹8,281.93 Cr`, *Note 42, p. 414*), with standalone Advanced Intermediates at ~45% exports and Phenolics (DPL) at ~4% exports (*MD&A, p. 141–142*).
