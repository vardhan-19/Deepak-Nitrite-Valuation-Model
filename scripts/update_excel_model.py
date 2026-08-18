"""
Update Deepak_Nitrite_Valuation_Model.xlsx with:
1. A clean, formula-driven 'Financial_Ratios' tab (FY21-FY31E historicals & projections
   plus a 3-peer FY26 comparison against Aarti Industries and Vinati Organics).
2. An EV/EBITDA Exit Multiple cross-check table on the 'DCF' tab (below Row 71,
   preserving all existing cell addresses and Sensitivity/Comps links).
3. Live recalculation and 3-scenario (Base/Bull/Bear) balance-sheet verification
   via Microsoft Excel COM.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


MODEL_PATH = Path(__file__).resolve().parent.parent / "model" / "Deepak_Nitrite_Valuation_Model.xlsx"

# Clean institutional palette (matching existing workbook style)
NAVY_FILL = PatternFill("solid", fgColor="1B365D")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
ACCENT_FILL = PatternFill("solid", fgColor="EEF4FA")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="E2EFDA")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="333333")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=10, bold=True, color="1B365D")
LABEL_FONT = Font(name="Calibri", size=10, color="000000")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="000000")
NOTE_FONT = Font(name="Calibri", size=9, italic=True, color="555555")
INPUT_FONT = Font(name="Calibri", size=10, color="0000FF")

THIN_GRAY = Side(style="thin", color="D0D7DE")
MED_NAVY = Side(style="medium", color="1B365D")
DOUBLE_NAVY = Side(style="double", color="1B365D")

CELL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
TOTAL_BORDER = Border(top=THIN_GRAY, bottom=DOUBLE_NAVY)


def style_section_banner(ws, row, title, max_col=13):
    ws.cell(row, 1, title)
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = SUBHEADER_FILL
        cell.font = SECTION_FONT
        cell.border = Border(top=MED_NAVY, bottom=THIN_GRAY)


def build_financial_ratios_sheet(wb):
    """Create or rebuild the Financial_Ratios tab positioned right after Cash_Flow."""
    if "Financial_Ratios" in wb.sheetnames:
        del wb["Financial_Ratios"]

    insert_idx = wb.sheetnames.index("Cash_Flow") + 1
    ws = wb.create_sheet("Financial_Ratios", index=insert_idx)
    ws.views.sheetView[0].showGridLines = True

    # Title Banner
    ws.merge_cells("A1:M1")
    ws["A1"] = "FINANCIAL RATIOS, DUPONT ANALYSIS & PEER CREDIT BENCHMARKING"
    ws["A1"].font = TITLE_FONT
    ws["A1"].fill = NAVY_FILL
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:M2")
    ws["A2"] = (
        "Deepak Nitrite Limited (NSE: DEEPAKNTR) — FY21–FY26 Actuals & FY27E–FY31E Active Scenario "
        "(Linked Live to 3-Statement Model & Comps)"
    )
    ws["A2"].font = SUBTITLE_FONT
    ws.row_dimensions[2].height = 18

    # Column Headers (Row 4)
    years = ["FY21", "FY22", "FY23", "FY24", "FY25", "FY26", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    headers = ["Metric / Financial Ratio", "Formula / Definition"] + years
    for idx, text in enumerate(headers, start=1):
        c = ws.cell(4, idx, text)
        c.font = HEADER_FONT
        c.fill = NAVY_FILL
        c.alignment = Alignment(horizontal="left" if idx <= 2 else "center", vertical="center")
    ws.row_dimensions[4].height = 22

    # Helper closures returning exact cell addresses for FY21-FY31E (cols C..M, index 3..13)
    # Historicals FY21-FY25 (cols C..G) use Assumptions BS rows; FY26-FY31E (cols H..M) use Balance_Sheet.
    def bs_equity(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}24" if col_idx <= 7 else f"Balance_Sheet!{L}42"

    def bs_debt(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}25" if col_idx <= 7 else f"Balance_Sheet!{L}52"

    def bs_cash(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}26" if col_idx <= 7 else f"Balance_Sheet!{L}17"

    def bs_net_fa(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}27" if col_idx <= 7 else f"Balance_Sheet!{L}12"

    def bs_cwip(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}28" if col_idx <= 7 else f"Balance_Sheet!{L}22"

    def bs_total_assets(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}29" if col_idx <= 7 else f"Balance_Sheet!{L}26"

    def bs_inventory(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}30" if col_idx <= 7 else f"Balance_Sheet!{L}15"

    def bs_receivables(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}31" if col_idx <= 7 else f"Balance_Sheet!{L}16"

    def bs_payables(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}32" if col_idx <= 7 else f"Balance_Sheet!{L}31"

    def opex_ex_da(col_idx):
        L = get_column_letter(col_idx)
        return f"Assumptions!{L}8" if col_idx <= 8 else f"SUM(Income_Statement!{L}8:{L}11)"

    def write_ratio_row(row, label, definition, formula_fn, num_fmt, bold=False, highlight=False):
        ws.cell(row, 1, label).font = BOLD_FONT if bold else LABEL_FONT
        ws.cell(row, 2, definition).font = NOTE_FONT
        for col_idx in range(3, 14):
            cell = ws.cell(row, col_idx, formula_fn(col_idx))
            cell.number_format = num_fmt
            cell.font = BOLD_FONT if bold else LABEL_FONT
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = TOTAL_BORDER if bold else CELL_BORDER
            if highlight:
                cell.fill = HIGHLIGHT_FILL
        ws.cell(row, 1).border = TOTAL_BORDER if bold else CELL_BORDER
        ws.cell(row, 2).border = TOTAL_BORDER if bold else CELL_BORDER
        if highlight:
            ws.cell(row, 1).fill = HIGHLIGHT_FILL
            ws.cell(row, 2).fill = HIGHLIGHT_FILL

    # SECTION 1: PROFITABILITY
    style_section_banner(ws, 6, "1. PROFITABILITY & GROWTH RATIOS")
    write_ratio_row(
        7, "Revenue Growth (% YoY)", "(Rev_t - Rev_t-1) / Rev_t-1",
        lambda c: "N/A" if c == 3 else f"=(Income_Statement!{get_column_letter(c)}5-Income_Statement!{get_column_letter(c-1)}5)/Income_Statement!{get_column_letter(c-1)}5",
        "0.0%"
    )
    write_ratio_row(
        8, "EBITDA Margin (%)", "EBITDA (Pre-D&A) / Revenue",
        lambda c: f"=Income_Statement!{get_column_letter(c)}13/Income_Statement!{get_column_letter(c)}5",
        "0.0%", bold=True
    )
    write_ratio_row(
        9, "EBIT Margin (%)", "EBIT / Revenue",
        lambda c: f"=Income_Statement!{get_column_letter(c)}18/Income_Statement!{get_column_letter(c)}5",
        "0.0%"
    )
    write_ratio_row(
        10, "Net Profit Margin (%)", "PAT / Revenue",
        lambda c: f"=Income_Statement!{get_column_letter(c)}28/Income_Statement!{get_column_letter(c)}5",
        "0.0%"
    )

    # SECTION 2: WORKING CAPITAL EFFICIENCY
    style_section_banner(ws, 12, "2. WORKING CAPITAL EFFICIENCY (DAYS)")
    write_ratio_row(
        13, "Receivable Days (DSO)", "(Trade Receivables / Revenue) × 365",
        lambda c: f"=({bs_receivables(c)}/Income_Statement!{get_column_letter(c)}5)*365",
        "0.0"
    )
    write_ratio_row(
        14, "Inventory Days (DIO)", "(Inventory / Operating Costs excl. D&A) × 365",
        lambda c: f"=({bs_inventory(c)}/{opex_ex_da(c)})*365",
        "0.0"
    )
    write_ratio_row(
        15, "Payable Days (DPO)", "(Trade Payables / Operating Costs excl. D&A) × 365",
        lambda c: f"=({bs_payables(c)}/{opex_ex_da(c)})*365",
        "0.0"
    )
    write_ratio_row(
        16, "Cash Conversion Cycle (CCC)", "DSO + DIO − DPO",
        lambda c: f"={get_column_letter(c)}13+{get_column_letter(c)}14-{get_column_letter(c)}15",
        "0.0", bold=True, highlight=True
    )

    # SECTION 3: CAPITAL EFFICIENCY & DUPONT (CHEME LINK)
    style_section_banner(ws, 18, "3. CAPITAL EFFICIENCY, ROCE & DUPONT ROE (CHEME DEBOTTLENECKING → CAPEX CYCLE)")
    write_ratio_row(
        19, "Net Profit Margin (%)", "PAT / Revenue (DuPont Component 1)",
        lambda c: f"={get_column_letter(c)}10",
        "0.0%"
    )
    write_ratio_row(
        20, "Asset Turnover (x)", "Revenue / Closing Total Assets (Component 2)",
        lambda c: f"=Income_Statement!{get_column_letter(c)}5/{bs_total_assets(c)}",
        "0.00\"x\""
    )
    write_ratio_row(
        21, "Equity Multiplier (x)", "Closing Total Assets / Shareholders' Equity (Component 3)",
        lambda c: f"={bs_total_assets(c)}/{bs_equity(c)}",
        "0.00\"x\""
    )
    write_ratio_row(
        22, "DuPont ROE (%)", "Net Margin × Asset Turnover × Equity Multiplier",
        lambda c: f"={get_column_letter(c)}19*{get_column_letter(c)}20*{get_column_letter(c)}21",
        "0.0%", bold=True, highlight=True
    )
    write_ratio_row(
        23, "Direct ROE Cross-Check (%)", "PAT / Closing Shareholders' Equity (Must Match DuPont)",
        lambda c: f"=Income_Statement!{get_column_letter(c)}28/{bs_equity(c)}",
        "0.0%"
    )
    write_ratio_row(
        24, "Capital Employed (₹ Cr)", "Shareholders' Equity + Total Debt",
        lambda c: f"={bs_equity(c)}+{bs_debt(c)}",
        "#,##0"
    )
    write_ratio_row(
        25, "ROCE (%)", "EBIT / Capital Employed",
        lambda c: f"=Income_Statement!{get_column_letter(c)}18/{get_column_letter(c)}24",
        "0.0%", bold=True, highlight=True
    )
    write_ratio_row(
        26, "Fixed Asset + CWIP Turnover (x)", "Revenue / (Net Fixed Assets + CWIP)",
        lambda c: f"=Income_Statement!{get_column_letter(c)}5/({bs_net_fa(c)}+{bs_cwip(c)})",
        "0.00\"x\""
    )
    write_ratio_row(
        27, "CWIP Share of Plant Assets (%)", "CWIP / (Net Fixed Assets + CWIP) — Capex Drag Indicator",
        lambda c: f"={bs_cwip(c)}/({bs_net_fa(c)}+{bs_cwip(c)})",
        "0.0%"
    )

    # SECTION 4: LEVERAGE & CREDIT RISK
    style_section_banner(ws, 29, "4. LEVERAGE, LIQUIDITY & CREDIT COVERAGE (CAPEX CYCLE STRESS)")
    write_ratio_row(
        30, "Total Debt incl. Leases (₹ Cr)", "Term Borrowings + Revolver + Ind AS 116 Leases",
        lambda c: f"={bs_debt(c)}",
        "#,##0"
    )
    write_ratio_row(
        31, "Net Debt (₹ Cr)", "Total Debt − Cash & Cash Equivalents",
        lambda c: f"={bs_debt(c)}-{bs_cash(c)}",
        "#,##0"
    )
    write_ratio_row(
        32, "Debt / Equity (x)", "Total Debt / Shareholders' Equity",
        lambda c: f"={bs_debt(c)}/{bs_equity(c)}",
        "0.00\"x\""
    )
    write_ratio_row(
        33, "Net Debt / EBITDA (x)", "Net Debt / Pre-D&A EBITDA (Watch >2.5x | High >4.0x)",
        lambda c: f"={get_column_letter(c)}31/Income_Statement!{get_column_letter(c)}13",
        "0.00\"x\"", bold=True
    )
    write_ratio_row(
        34, "Interest Coverage Ratio (ICR)", "EBIT / Interest Expense (Watch <3.0x | High <1.5x)",
        lambda c: f"=IF(Income_Statement!{get_column_letter(c)}21=0,99.9,Income_Statement!{get_column_letter(c)}18/Income_Statement!{get_column_letter(c)}21)",
        "0.00\"x\"", bold=True
    )
    write_ratio_row(
        35, "Credit Risk Status", "Healthy / Watch (>2.5x ND/EBITDA or <3.0x ICR) / High Risk (>4.0x or <1.5x)",
        lambda c: f'=IF(OR({get_column_letter(c)}33>4,{get_column_letter(c)}34<1.5),"HIGH RISK",IF(OR({get_column_letter(c)}33>2.5,{get_column_letter(c)}34<3),"WATCH","HEALTHY"))',
        "@", bold=True
    )
    for col_idx in range(3, 14):
        ws.cell(35, col_idx).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(35, col_idx).fill = WARN_FILL

    # SECTION 5: 3-PEER FY26 BENCHMARKING TABLE
    style_section_banner(ws, 38, "5. THREE-PEER FINANCIAL & CREDIT COMPARISON (FY26 CONSOLIDATED)", max_col=7)

    peer_headers = [
        "Metric (FY26 Consolidated)", "Units", "Deepak Nitrite", "Aarti Industries",
        "Vinati Organics", "Peer Median (Ex-DN)", "Analytical Takeaway"
    ]
    for idx, text in enumerate(peer_headers, start=1):
        c = ws.cell(39, idx, text)
        c.font = HEADER_FONT
        c.fill = NAVY_FILL
        c.alignment = Alignment(horizontal="left" if idx in (1, 7) else "center", vertical="center")
    ws.row_dimensions[39].height = 22

    # Reference rows for peer BS inputs (sourced from Aarti_Industries_Summary.txt & Vinati_Organics_Summary.txt)
    peer_rows = [
        ("Revenue", "₹ Cr", "=Comps!B9", "=Comps!C9", "=Comps!D9", "=MEDIAN(D40:E40)", "#,##0", "Deepak & Aarti operate at ~₹8,000 Cr scale vs niche Vinati"),
        ("EBITDA (Pre-D&A)", "₹ Cr", "=Comps!B10", "=Comps!C10", "=Comps!D10", "=MEDIAN(D41:E41)", "#,##0", "Standardized pre-D&A EBITDA across all three companies"),
        ("EBITDA Margin", "%", "=Comps!B11", "=Comps!C11", "=Comps!D11", "=MEDIAN(D42:E42)", "0.0%", "Vinati niche specialty (29.4%) vs commodity-exposed spreads"),
        ("EBIT", "₹ Cr", "=Comps!B10-Comps!B14", "=Comps!C10-Comps!C14", "=Comps!D10-Comps!D14", "=MEDIAN(D43:E43)", "#,##0", "Aarti D&A (₹474 Cr) heavily weighs on EBIT after capex"),
        ("Net Profit (PAT)", "₹ Cr", "=Comps!B12", "=Comps!C12", "=Comps!D12", "=MEDIAN(D44:E44)", "#,##0", "Deepak PAT higher than Aarti despite slightly lower revenue"),
        ("Net Profit Margin", "%", "=Comps!B13", "=Comps!C13", "=Comps!D13", "=MEDIAN(D45:E45)", "0.0%", "Vinati leads at 19.9%; Aarti compressed by ₹340 Cr interest"),
        ("Shareholders' Equity", "₹ Cr", "=Balance_Sheet!H42", 5955, 3161, "=MEDIAN(D46:E46)", "#,##0", "Audited/Screener FY26 Consolidated Shareholders' Equity"),
        ("Total Assets", "₹ Cr", "=Balance_Sheet!H26", 13299, 3590, "=MEDIAN(D47:E47)", "#,##0", "Aarti asset base reflects heavy multi-year capex deployment"),
        ("Total Debt (Borrowings)", "₹ Cr", "=Comps!B25", "=Comps!C25", "=Comps!D25", "=MEDIAN(D48:E48)", "#,##0", "Vinati debt-free; Aarti carries ₹4,966 Cr debt; DN ramping"),
        ("Cash & Equivalents (FY25 AR)", "₹ Cr", "=Comps!B26", "=Comps!C26", "=Comps!D26", "=MEDIAN(D49:E49)", "#,##0.0", "All 3 cash figures verified from Audited FY25 Annual Reports"),
        ("Net Debt", "₹ Cr", "=C48-C49", "=D48-D49", "=E48-E49", "=MEDIAN(D50:E50)", "#,##0", "DN Net Debt ₹1,459 Cr today, set to climb during FY27E-30E"),
        ("Gross Debt / EBITDA", "x", "=C48/C41", "=D48/D41", "=E48/E41", "=MEDIAN(D51:E51)", "0.00\"x\"", "Aarti 4.26x illustrates leverage risk of capex in down-cycle"),
        ("Net Debt / EBITDA", "x", "=C50/C41", "=D50/D41", "=E50/E41", "=MEDIAN(D52:E52)", "0.00\"x\"", "DN starts at 1.48x (healthy) before peaking at 3.59x Base"),
        ("Interest Coverage (EBIT/Int)", "x", "=C43/Comps!B15", "=D43/Comps!C15", '="Debt-Free"', "=D53", "0.00\"x\"", "DN 15.6x vs Aarti 2.04x; Vinati has ₹0 interest expense"),
        ("Asset Turnover", "x", "=C40/C47", "=D40/D47", "=E40/E47", "=MEDIAN(D54:E54)", "0.00\"x\"", "DN 0.91x leads peers due to debottlenecked Phenol plant"),
        ("ROE (PAT / Closing Equity)", "%", "=C44/C46", "=D44/D46", "=E44/E46", "=MEDIAN(D55:E55)", "0.0%", "Vinati 14.0% vs DN 9.4% vs Aarti 7.0%"),
        ("ROCE (EBIT / Cap. Employed)", "%", "=C43/(C46+C48)", "=D43/(D46+D48)", "=E43/(E46+E48)", "=MEDIAN(D56:E56)", "0.0%", "Vinati 17.2% (Screener 19.8% avg CE); Aarti 6.3% (6.85% avg)"),
        ("EV / EBITDA", "x", "=Comps!B32", "=Comps!C32", "=Comps!D32", "=Comps!F34", "0.00\"x\"", "DN trades at 24.4x vs Peer-Only Median 20.3x (growth priced in)"),
        ("P / E", "x", "=Comps!B33", "=Comps!C33", "=Comps!D33", "=MEDIAN(D58:E58)", "0.00\"x\"", "Market prices DN at 41.1x looking through capex valley"),
    ]

    for offset, (label, unit, dn_f, aarti_f, vinati_f, med_f, fmt, note) in enumerate(peer_rows):
        r = 40 + offset
        is_key = label in ("EBITDA Margin", "Net Debt / EBITDA", "Interest Coverage (EBIT/Int)", "ROCE (EBIT / Cap. Employed)", "EV / EBITDA")
        ws.cell(r, 1, label).font = BOLD_FONT if is_key else LABEL_FONT
        ws.cell(r, 2, unit).font = NOTE_FONT
        ws.cell(r, 2).alignment = Alignment(horizontal="center")

        for col_i, val in [(3, dn_f), (4, aarti_f), (5, vinati_f), (6, med_f)]:
            cell = ws.cell(r, col_i, val)
            cell.number_format = fmt
            if isinstance(val, (int, float)):
                cell.font = INPUT_FONT
            else:
                cell.font = BOLD_FONT if is_key else LABEL_FONT
            cell.alignment = Alignment(horizontal="right" if not (isinstance(val, str) and "Debt-Free" in val) else "center")

        ws.cell(r, 7, note).font = NOTE_FONT
        for col_i in range(1, 8):
            ws.cell(r, col_i).border = CELL_BORDER
            if is_key:
                ws.cell(r, col_i).fill = ACCENT_FILL

    # Column widths
    widths = {1: 34, 2: 38, 3: 13, 4: 13, 5: 13, 6: 14, 7: 44, 8: 11, 9: 11, 10: 11, 11: 11, 12: 11, 13: 11}
    for col_i, w in widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = w
    ws.freeze_panes = "C5"


def add_exit_multiple_crosscheck_to_dcf(wb):
    """Add EV/EBITDA Exit Multiple cross-check below Row 71 on DCF tab without moving existing cells."""
    ws = wb["DCF"]

    # Unmerge and clear rows 73-88 if re-running script
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= 73:
            ws.unmerge_cells(str(rng))
    for r in range(73, 90):
        for c in range(1, 8):
            ws.cell(r, c).value = None
            ws.cell(r, c).fill = PatternFill(fill_type=None)
            ws.cell(r, c).border = Border()

    style_section_banner(ws, 73, "EXIT MULTIPLE CROSS-CHECK (EV/EBITDA ON FY31E POST-CAPEX EBITDA)", max_col=6)
    ws.merge_cells("A74:F74")
    ws["A74"] = (
        "Why needed: 5-year Gordon Growth (₹404) penalizes negative explicit UFCFs during the ₹7,875 Cr capex wave. "
        "Applying a normalized EV/EBITDA exit multiple to FY31E EBITDA bridges DCF to Peer Comps (₹1,363–₹1,410)."
    )
    ws["A74"].font = NOTE_FONT
    ws["A74"].alignment = Alignment(wrap_text=True)
    ws.row_dimensions[74].height = 28

    col_headers = ["Exit Multiple Valuation Bridge", "Units", "Conservative (12.0x)", "Normalized Base (15.0x)", "Peer-Discount (18.0x)"]
    for idx, text in enumerate(col_headers, start=1):
        c = ws.cell(75, idx, text)
        c.font = HEADER_FONT
        c.fill = NAVY_FILL
        c.alignment = Alignment(horizontal="left" if idx <= 2 else "center")

    rows = [
        (76, "FY31E Projected EBITDA (Active Scenario)", "₹ Cr", "=Income_Statement!$M$13", "=Income_Statement!$M$13", "=Income_Statement!$M$13", "#,##0.0", False),
        (77, "Assumed Terminal EV / EBITDA Multiple", "x", 12.0, 15.0, 18.0, "0.0\"x\"", False),
        (78, "Undiscounted Terminal Value (FY31E)", "₹ Cr", "=C76*C77", "=D76*D77", "=E76*E77", "#,##0.0", False),
        (79, "PV of Terminal Value (at Active WACC, 4.5 yrs)", "₹ Cr", "=C78/(1+$B$28)^4.5", "=D78/(1+$B$28)^4.5", "=E78/(1+$B$28)^4.5", "#,##0.0", False),
        (80, "(+) Sum of PV of Explicit UFCFs (FY27E–FY31E)", "₹ Cr", "=$B$39", "=$B$39", "=$B$39", "#,##0.0", False),
        (81, "Implied Enterprise Value (Exit Multiple)", "₹ Cr", "=C79+C80", "=D79+D80", "=E79+E80", "#,##0.0", True),
        (82, "(-) Total Debt FY26", "₹ Cr", "=$B$59", "=$B$59", "=$B$59", "#,##0.0", False),
        (83, "(+) Cash & Equivalents FY26", "₹ Cr", "=$B$60", "=$B$60", "=$B$60", "#,##0.0", False),
        (84, "Implied Equity Value", "₹ Cr", "=C81-C82+C83", "=D81-D82+D83", "=E81-E82+E83", "#,##0.0", True),
        (85, "Implied Share Price (Exit Multiple DCF)", "₹/sh", "=C84/$B$66", "=D84/$B$66", "=E84/$B$66", "₹#,##0.00", True),
        (86, "Upside / (Downside) vs. CMP (₹1,662)", "%", "=(C85-$B$69)/$B$69", "=(D85-$B$69)/$B$69", "=(E85-$B$69)/$B$69", "0.0%", True),
    ]

    for r, label, unit, f1, f2, f3, fmt, is_bold in rows:
        ws.cell(r, 1, label).font = BOLD_FONT if is_bold else LABEL_FONT
        ws.cell(r, 2, unit).font = NOTE_FONT
        ws.cell(r, 2).alignment = Alignment(horizontal="center")
        for col_i, val in [(3, f1), (4, f2), (5, f3)]:
            c = ws.cell(r, col_i, val)
            c.number_format = fmt
            c.font = INPUT_FONT if isinstance(val, (int, float)) else (BOLD_FONT if is_bold else LABEL_FONT)
            c.alignment = Alignment(horizontal="right")
        for col_i in range(1, 6):
            ws.cell(r, col_i).border = TOTAL_BORDER if r == 85 else CELL_BORDER
            if r == 85:
                ws.cell(r, col_i).fill = HIGHLIGHT_FILL

    # Ensure comfortable column widths on DCF
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 44)
    for col_l in ("C", "D", "E"):
        ws.column_dimensions[col_l].width = max(ws.column_dimensions[col_l].width or 0, 20)


def recalculate_and_verify_with_excel_com(workbook_path: Path):
    """Recalculate workbook via live Microsoft Excel COM and check all 3 scenarios."""
    import win32com.client

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(workbook_path.resolve()))
        excel.Iteration = True
        excel.MaxIterations = 100
        excel.MaxChange = 0.0001

        def recalc_scenario(scenario_name):
            assump = wb.Worksheets("Assumptions")
            assump.Range("B113").Value = scenario_name
            # Reset circular loop cleanly via breaker 0 -> 1 so average-debt interest converges cleanly
            assump.Range("B114").Value = 0
            excel.CalculateFullRebuild()
            assump.Range("B114").Value = 1
            excel.CalculateFullRebuild()

        results = {}
        for scenario in ("Base", "Bull", "Bear"):
            recalc_scenario(scenario)

            bs = wb.Worksheets("Balance_Sheet")
            dcf = wb.Worksheets("DCF")
            fr = wb.Worksheets("Financial_Ratios")
            inc = wb.Worksheets("Income_Statement")

            max_bs_diff = max(abs(float(bs.Range(f"{col}48").Value or 0)) for col in ("H", "I", "J", "K", "L", "M"))
            results[scenario] = {
                "max_bs_diff": max_bs_diff,
                "dcf_gordon_price": float(dcf.Range("B67").Value),
                "dcf_exit_12x": float(dcf.Range("C85").Value),
                "dcf_exit_15x": float(dcf.Range("D85").Value),
                "dcf_exit_18x": float(dcf.Range("E85").Value),
                "fy31_rev": float(inc.Range("M5").Value),
                "fy31_ebitda": float(inc.Range("M13").Value),
                "peak_nd_ebitda": max(float(fr.Range(f"{col}33").Value) for col in ("I", "J", "K", "L", "M")),
                "min_icr": min(float(fr.Range(f"{col}34").Value) for col in ("I", "J", "K", "L", "M")),
                "fy26_roce": float(fr.Range("H25").Value),
                "fy26_dupont_roe": float(fr.Range("H22").Value),
                "fy26_direct_roe": float(fr.Range("H23").Value),
            }

        # Reset back to Base scenario and save cached values
        recalc_scenario("Base")

        # Scan every sheet for Excel errors
        error_cells = []
        excel_error_codes = {-2146826281, -2146826246, -2146826259, -2146826265, -2146826273, -2146826252}
        for sheet in wb.Worksheets:
            used = sheet.UsedRange
            vals = used.Value
            if vals is None:
                continue
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            for r_i, row in enumerate(vals, start=1):
                if not isinstance(row, tuple):
                    row = (row,)
                for c_i, val in enumerate(row, start=1):
                    if isinstance(val, int) and val in excel_error_codes:
                        error_cells.append(f"{sheet.Name}!R{r_i}C{c_i}")
                    elif isinstance(val, str) and val.startswith("#"):
                        error_cells.append(f"{sheet.Name}!R{r_i}C{c_i}={val}")

        wb.Save()
        wb.Close(SaveChanges=False)
        return results, error_cells
    finally:
        excel.Quit()


def main():
    print(f"Loading workbook: {MODEL_PATH}")
    wb = openpyxl.load_workbook(MODEL_PATH)
    # Preserve iterative calculation flags for the Interest <-> Revolver cash sweep loop
    wb.calculation.iterate = True
    wb.calculation.iterateCount = 100
    wb.calculation.iterateDelta = 0.0001
    build_financial_ratios_sheet(wb)
    add_exit_multiple_crosscheck_to_dcf(wb)
    wb.save(MODEL_PATH)
    print("Saved structural additions. Running live Excel COM recalculation...")

    results, error_cells = recalculate_and_verify_with_excel_com(MODEL_PATH)
    print("\n=== LIVE EXCEL COM VERIFICATION (3 SCENARIOS) ===")
    for scen, m in results.items():
        print(
            f"  {scen:4s} | Max BS Diff: {m['max_bs_diff']:.6f} | "
            f"Gordon DCF: ₹{m['dcf_gordon_price']:.2f} | "
            f"Exit 12x/15x/18x: ₹{m['dcf_exit_12x']:.0f} / ₹{m['dcf_exit_15x']:.0f} / ₹{m['dcf_exit_18x']:.0f} | "
            f"Peak ND/EBITDA: {m['peak_nd_ebitda']:.2f}x | Min ICR: {m['min_icr']:.2f}x"
        )
    print(f"  FY26 ROCE: {results['Base']['fy26_roce']*100:.2f}% | "
          f"DuPont ROE: {results['Base']['fy26_dupont_roe']*100:.2f}% vs Direct ROE: {results['Base']['fy26_direct_roe']*100:.2f}%")
    print(f"  Formula Error Cells Across All 9 Tabs: {len(error_cells)} {error_cells}")
    assert len(error_cells) == 0, f"Excel formula errors found: {error_cells}"
    for scen, m in results.items():
        assert m["max_bs_diff"] < 0.01, f"Balance sheet out of balance in {scen}: {m['max_bs_diff']}"
    print("ALL CHECKS PASSED ✅")


if __name__ == "__main__":
    main()
