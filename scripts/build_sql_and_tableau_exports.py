"""
Extract live scenario outputs from model/Deepak_Nitrite_Valuation_Model.xlsx
via Excel COM, build sql/deepak_financial_analysis.db, execute the five SQL
queries, export Tableau CSVs (tableau/data/*.csv), and render 300 DPI preview
charts.
"""

from pathlib import Path
import sqlite3
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = Path(__file__).resolve().parent.parent
MODEL_PATH = ROOT / "model" / "Deepak_Nitrite_Valuation_Model.xlsx"
SQL_DIR = ROOT / "sql"
QUERY_DIR = SQL_DIR / "queries"
DB_PATH = SQL_DIR / "deepak_financial_analysis.db"
TABLEAU_DATA_DIR = ROOT / "tableau" / "data"
PREVIEW_DIR = ROOT / "tableau" / "preview_charts"
DELIVERABLES_DIR = ROOT / "deliverables"


def extract_live_excel_data(workbook_path: Path):
    """Pull live Base/Bull/Bear scenario projections, FX table, and valuation summary via COM."""
    import win32com.client

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(workbook_path.resolve()), ReadOnly=True)
        excel.Iteration = True
        excel.MaxIterations = 100
        excel.MaxChange = 0.0001

        def switch_scenario(name):
            assump = wb.Worksheets("Assumptions")
            assump.Range("B113").Value = name
            assump.Range("B114").Value = 0
            excel.CalculateFullRebuild()
            assump.Range("B114").Value = 1
            excel.CalculateFullRebuild()

        # 1. Extract Base, Bull, Bear FY26-FY31E scenario rows
        scenario_rows = []
        valuation_summary = {}
        cols = [("H", "FY26"), ("I", "FY27E"), ("J", "FY28E"), ("K", "FY29E"), ("L", "FY30E"), ("M", "FY31E")]

        for scen in ("Base", "Bull", "Bear"):
            switch_scenario(scen)
            inc = wb.Worksheets("Income_Statement")
            bs = wb.Worksheets("Balance_Sheet")
            cf = wb.Worksheets("Cash_Flow")
            fr = wb.Worksheets("Financial_Ratios")
            dcf = wb.Worksheets("DCF")

            gordon_price = float(dcf.Range("B67").Value)
            exit_12x = float(dcf.Range("C85").Value)
            exit_15x = float(dcf.Range("D85").Value)
            exit_18x = float(dcf.Range("E85").Value)
            wacc = float(dcf.Range("B28").Value) * 100.0

            valuation_summary[scen] = {
                "wacc_pct": round(wacc, 2),
                "gordon_price": round(gordon_price, 2),
                "exit_12x": round(exit_12x, 2),
                "exit_15x": round(exit_15x, 2),
                "exit_18x": round(exit_18x, 2),
            }

            for col, fy in cols:
                rev = float(inc.Range(f"{col}5").Value)
                ebitda = float(inc.Range(f"{col}13").Value)
                ebitda_m = float(inc.Range(f"{col}14").Value) * 100.0
                ebit = float(inc.Range(f"{col}18").Value)
                interest = float(inc.Range(f"{col}21").Value)
                pat = float(inc.Range(f"{col}28").Value)
                capex = 1197.0 if fy == "FY26" else abs(float(cf.Range(f"{col}21").Value))
                cwip = float(bs.Range(f"{col}22").Value)
                tot_debt = float(bs.Range(f"{col}52").Value)
                rcf = float(bs.Range(f"{col}32").Value)
                net_debt = float(bs.Range(f"{col}53").Value)
                nd_ebitda = float(bs.Range(f"{col}54").Value)
                icr = float(bs.Range(f"{col}55").Value)
                roce = float(fr.Range(f"{col}25").Value) * 100.0
                ufcf = float(cf.Range(f"{col}46").Value)

                scenario_rows.append({
                    "scenario": scen,
                    "fiscal_year": fy,
                    "revenue_cr": round(rev, 2),
                    "ebitda_cr": round(ebitda, 2),
                    "ebitda_margin_pct": round(ebitda_m, 2),
                    "ebit_cr": round(ebit, 2),
                    "interest_cr": round(interest, 2),
                    "pat_cr": round(pat, 2),
                    "capex_cr": round(capex, 2),
                    "cwip_cr": round(cwip, 2),
                    "total_debt_cr": round(tot_debt, 2),
                    "rcf_balance_cr": round(rcf, 2),
                    "net_debt_cr": round(net_debt, 2),
                    "net_debt_to_ebitda": round(nd_ebitda, 2),
                    "interest_coverage": round(icr, 2),
                    "roce_pct": round(roce, 2),
                    "ufcf_cr": round(ufcf, 2),
                    "gordon_dcf_price": round(gordon_price, 2),
                    "exit_15x_dcf_price": round(exit_15x, 2),
                })

        # 2. Extract FX sensitivity from Income_Statement (Base)
        switch_scenario("Base")
        inc = wb.Worksheets("Income_Statement")
        fx_rows = []
        for r in range(42, 46):
            fx_rows.append({
                "fx_scenario": str(inc.Range(f"A{r}").Value),
                "inr_usd": round(float(inc.Range(f"B{r}").Value), 2),
                "adj_revenue_cr": round(float(inc.Range(f"C{r}").Value), 2),
                "adj_rm_cost_cr": round(float(inc.Range(f"D{r}").Value), 2),
                "adj_ebitda_cr": round(float(inc.Range(f"E{r}").Value), 2),
                "ebitda_margin_pct": round(float(inc.Range(f"F{r}").Value) * 100.0, 2),
                "margin_impact_bps": round(float(inc.Range(f"G{r}").Value), 1),
            })

        wb.Close(SaveChanges=False)
        return scenario_rows, valuation_summary, fx_rows
    finally:
        excel.Quit()


def build_sqlite_database(scenario_rows):
    """Create the clean 4-table SQLite database."""
    SQL_DIR.mkdir(parents=True, exist_ok=True)
    if DB_PATH.exists():
        DB_PATH.unlink()

    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    # Table 1: annual_financials
    cur.execute("""
        CREATE TABLE annual_financials (
            company TEXT NOT NULL,
            ticker TEXT NOT NULL,
            fiscal_year TEXT NOT NULL,
            revenue_cr REAL,
            opex_ex_da_cr REAL,
            ebitda_cr REAL,
            depreciation_cr REAL,
            ebit_cr REAL,
            interest_cr REAL,
            other_income_cr REAL,
            pbt_cr REAL,
            pat_cr REAL,
            shareholders_equity_cr REAL,
            total_debt_cr REAL,
            cash_equivalents_cr REAL,
            net_fixed_assets_cr REAL,
            cwip_cr REAL,
            total_assets_cr REAL,
            inventory_cr REAL,
            trade_receivables_cr REAL,
            trade_payables_cr REAL,
            cfo_cr REAL,
            capex_cr REAL,
            fcf_cr REAL,
            market_cap_cr REAL,
            enterprise_value_cr REAL,
            data_source TEXT,
            PRIMARY KEY (company, fiscal_year)
        )
    """)

    # Standardized historicals matching Income_Statement_Summary.txt, Balance_Sheet_Summary.txt,
    # Cash_Flow_Summary.txt, Aarti_Industries_Summary.txt, and Vinati_Organics_Summary.txt
    annual_data = [
        # Deepak Nitrite FY21–FY26
        ("Deepak Nitrite", "DEEPAKNTR", "FY21", 4360, 3108, 1252, 153, 1099, 77, 20, 1042, 776,
         2346.00, 590.00, 14.00, 1864.00, 220.00, 3567.00, 644.00, 737.00, 624.00,
         1002, 214, 788, None, None, "Screener Consolidated"),
        ("Deepak Nitrite", "DEEPAKNTR", "FY22", 6802, 5196, 1607, 178, 1429, 36, 42, 1434, 1067,
         3338.44, 315.03, 22.85, 1963.43, 122.23, 4430.46, 584.55, 1129.06, 511.71,
         824, 186, 638, None, None, "FY23 AR p.320 + Screener"),
        ("Deepak Nitrite", "DEEPAKNTR", "FY23", 7972, 6680, 1292, 166, 1126, 27, 46, 1146, 852,
         4089.96, 72.86, 37.64, 1941.61, 300.83, 5128.74, 893.07, 1309.52, 661.76,
         650, 360, 290, None, None, "FY23 AR p.320 + Screener"),
        ("Deepak Nitrite", "DEEPAKNTR", "FY24", 7682, 6555, 1127, 166, 961, 15, 156, 1102, 811,
         4796.62, 286.08, 237.97, 2292.72, 773.51, 6096.22, 759.91, 1298.35, 537.66,
         874, 764, 110, None, None, "FY24 AR p.338 + Screener"),
        ("Deepak Nitrite", "DEEPAKNTR", "FY25", 8282, 7187, 1095, 195, 900, 31, 84, 953, 697,
         5388.67, 1267.01, 179.41, 2457.23, 1649.05, 7717.67, 926.40, 1273.81, 521.77,
         625, 1119, -494, None, None, "FY25 AR p.363 + Screener"),
        ("Deepak Nitrite", "DEEPAKNTR", "FY26", 7887, 6900, 987, 225, 762, 49, 44, 757, 551,
         5837.00, 1638.00, 179.41, 3270.00, 1828.00, 8654.00, 926.40, 1273.81, 521.77,
         539, 1197, -658, 22669.68, 24128.27, "Screener FY26 + FY25 AR Cash"),
        # Peer 1: Aarti Industries (FY26 Consolidated + FY25 AR Cash p.190)
        ("Aarti Industries", "AARTIIND", "FY26", 8286, 7119, 1167, 474, 693, 340, 12, 365, 419,
         5955.00, 4966.00, 199.39, 6556.00, 2030.00, 13299.00, None, None, None,
         None, None, None, 18166.26, 22932.87, "Screener FY26 + FY25 AR Cash p.190"),
        # Peer 2: Vinati Organics (FY26 Consolidated + FY25 AR Cash p.182)
        ("Vinati Organics", "VINATIORGA", "FY26", 2227, 1573, 654, 111, 543, 0, 53, 595, 444,
         3161.00, 0.00, 0.49, 2122.00, 214.00, 3590.00, None, None, None,
         None, None, None, 13709.14, 13708.65, "Screener FY26 + FY25 AR Cash p.182"),
    ]
    cur.executemany(
        f"INSERT INTO annual_financials VALUES ({','.join(['?']*27)})",
        annual_data
    )

    # Table 2: segment_performance (Deepak Nitrite AR Note 42)
    cur.execute("""
        CREATE TABLE segment_performance (
            fiscal_year TEXT NOT NULL,
            segment TEXT NOT NULL,
            revenue_cr REAL,
            ebit_cr REAL,
            depreciation_cr REAL,
            capex_cr REAL,
            export_share_pct REAL,
            notes TEXT,
            source_citation TEXT,
            PRIMARY KEY (fiscal_year, segment)
        )
    """)
    segment_data = [
        ("FY23", "Advanced Intermediates", 3033.55, 555.06, 76.15, 133.79, 45.0,
         "Specialty & agrochem intermediates; ~45% standalone exports", "DNL AR FY24 Note 42 p.388"),
        ("FY23", "Phenolics", 4970.49, 594.46, 89.99, 7.73, 4.0,
         "Phenol, Acetone, IPA via DPL; ~96% domestic sales", "DNL AR FY24 Note 42 p.388"),
        ("FY24", "Advanced Intermediates", 2723.88, 445.85, 88.06, 384.74, 45.0,
         "Global agrochem destocking hit specialty pricing", "BSE AR FY25 Note 42 p.413"),
        ("FY24", "Phenolics", 5003.45, 643.92, 77.60, 50.27, 4.0,
         "High utilization cushioned margin dip", "BSE AR FY25 Note 42 p.413"),
        ("FY25", "Advanced Intermediates", 2527.31, 175.70, 111.22, 183.16, 45.0,
         "Chinese dumping compressed AI EBIT margin to 7.0%", "BSE AR FY25 Note 42 p.413"),
        ("FY25", "Phenolics", 5805.10, 782.96, 83.21, 59.96, 4.0,
         "Phenol >165% util., Cumene 172%, IPA 134%; 13.5% EBIT margin", "BSE AR FY25 Note 42 p.413"),
    ]
    cur.executemany(
        "INSERT INTO segment_performance VALUES (?,?,?,?,?,?,?,?,?)",
        segment_data
    )

    # Table 3: macro_and_capacity
    cur.execute("""
        CREATE TABLE macro_and_capacity (
            fiscal_year TEXT PRIMARY KEY,
            brent_crude_usd_bbl REAL,
            inr_usd_ref REAL,
            phenol_capacity_ktpa REAL,
            phenol_utilization_pct REAL,
            polycarbonate_planned_ktpa REAL,
            macro_driver_note TEXT
        )
    """)
    macro_data = [
        ("FY21", 44.35, 74.2, 200.0, 115.0, 0.0, "Low COVID crude ($44/bbl) + tight spreads drove 28.7% peak EBITDA margin"),
        ("FY22", 80.55, 74.5, 250.0, 130.0, 0.0, "Post-COVID demand boom + rising crude ($81/bbl); debottlenecking lifted Asset Turnover to 1.54x"),
        ("FY23", 96.00, 80.4, 345.0, 155.0, 0.0, "Ukraine energy shock ($96/bbl peak) compressed EBITDA margin -742 bps to 16.2%"),
        ("FY24", 82.93, 82.8, 345.0, 160.0, 165.0, "Crude cooled to $83/bbl, yet Chinese oversupply kept squeezing chemical spreads (14.7%)"),
        ("FY25", 78.73, 84.5, 345.0, 165.0, 165.0, "Phenol >165% (Cumene 172%); 15-yr Petronet LNG 250 KTPA Propylene deal; China spread drag (13.2%)"),
        ("FY26", None, 83.0, 345.0, 165.0, 165.0, "Trough margins (12.5%) despite softer crude; CWIP reaches ₹1,828 Cr ahead of PC/Phenol II"),
    ]
    cur.executemany(
        "INSERT INTO macro_and_capacity VALUES (?,?,?,?,?,?,?)",
        macro_data
    )

    # Table 4: scenario_projections
    cur.execute("""
        CREATE TABLE scenario_projections (
            scenario TEXT NOT NULL,
            fiscal_year TEXT NOT NULL,
            revenue_cr REAL,
            ebitda_cr REAL,
            ebitda_margin_pct REAL,
            ebit_cr REAL,
            interest_cr REAL,
            pat_cr REAL,
            capex_cr REAL,
            cwip_cr REAL,
            total_debt_cr REAL,
            rcf_balance_cr REAL,
            net_debt_cr REAL,
            net_debt_to_ebitda REAL,
            interest_coverage REAL,
            roce_pct REAL,
            ufcf_cr REAL,
            gordon_dcf_price REAL,
            exit_15x_dcf_price REAL,
            PRIMARY KEY (scenario, fiscal_year)
        )
    """)
    for row in scenario_rows:
        cur.execute(
            f"INSERT INTO scenario_projections VALUES ({','.join(['?']*19)})",
            list(row.values())
        )

    conn.commit()
    return conn


def run_sql_queries_and_save_snapshot(conn):
    """Execute all 5 plain-English SQL queries and save formatted output snapshot."""
    query_files = sorted(QUERY_DIR.glob("*.sql"))
    results_map = {}
    lines = [
        "================================================================================",
        "  DEEPAK NITRITE LIMITED — SQL ANALYSIS RESULTS SNAPSHOT",
        "  Database: sql/deepak_financial_analysis.db (4 Clean Tables, 5 Business Queries)",
        "================================================================================",
        ""
    ]
    for qf in query_files:
        sql_text = qf.read_text(encoding="utf-8")
        df = pd.read_sql_query(sql_text, conn)
        results_map[qf.stem] = df
        lines.append(f"--- {qf.name} ---")
        lines.append(df.to_string(index=False))
        lines.append("")

    out_path = SQL_DIR / "query_results.txt"
    out_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"Saved formatted SQL query outputs -> {out_path}")
    return results_map


def export_tableau_csvs(conn, results_map, valuation_summary, fx_rows):
    """Export clean, zero-mess Tableau-ready CSVs for the 4-panel dashboard."""
    TABLEAU_DATA_DIR.mkdir(parents=True, exist_ok=True)

    # Panel 1: Macro & Margin Cycle (FY21-FY26)
    p1 = results_map["02_yoy_margin_vs_brent"].copy()
    p1.to_csv(TABLEAU_DATA_DIR / "panel1_macro_margin_cycle.csv", index=False)

    # Panel 2A: Segment Performance (AR Note 42, FY23-FY25)
    p2a = results_map["04_segment_profitability_capex"].copy()
    p2a.to_csv(TABLEAU_DATA_DIR / "panel2a_segment_performance.csv", index=False)

    # Panel 2B: DuPont, ROCE, Working Capital & CWIP Wave (FY21-FY26)
    p2b = results_map["01_dupont_roe_roce_trend"].merge(
        results_map["03_working_capital_ccc"], on="fiscal_year", how="left"
    )
    p2b.to_csv(TABLEAU_DATA_DIR / "panel2b_roce_dupont_cwip.csv", index=False)

    # Panel 3: Peer Benchmarking & Credit Stress Screening
    p3 = results_map["05_peer_ratio_stress_screening"].copy()
    p3.to_csv(TABLEAU_DATA_DIR / "panel3_peer_credit_benchmarking.csv", index=False)

    # Panel 4A: Scenario Credit & Capex Trajectory (FY26-FY31E)
    p4a = pd.read_sql_query("SELECT * FROM scenario_projections ORDER BY scenario, fiscal_year", conn)
    p4a.to_csv(TABLEAU_DATA_DIR / "panel4a_scenario_projections.csv", index=False)

    # Panel 4B: Valuation Range Summary (Football Field)
    val_rows = [
        {"method": "DCF — Gordon Growth (12x7 Sensitivity)", "low_inr": 156, "base_inr": 404, "high_inr": 1276, "cmp_inr": 1662, "category": "Intrinsic DCF"},
        {"method": "DCF — Exit Multiple (12x–18x FY31E EBITDA)", "low_inr": round(valuation_summary["Base"]["exit_12x"]), "base_inr": round(valuation_summary["Base"]["exit_15x"]), "high_inr": round(valuation_summary["Base"]["exit_18x"]), "cmp_inr": 1662, "category": "Intrinsic DCF"},
        {"method": "Trading Comps — EV / EBITDA (19.7x–24.4x)", "low_inr": 1315, "base_inr": 1410, "high_inr": 1662, "cmp_inr": 1662, "category": "Peer Comps"},
        {"method": "Trading Comps — P / E (30.9x–43.4x)", "low_inr": 1247, "base_inr": 1662, "high_inr": 1751, "cmp_inr": 1662, "category": "Peer Comps"},
        {"method": "52-Week NSE Trading Band", "low_inr": 1280, "base_inr": 1662, "high_inr": 1904, "cmp_inr": 1662, "category": "Market Reference"},
    ]
    pd.DataFrame(val_rows).to_csv(TABLEAU_DATA_DIR / "panel4b_valuation_range.csv", index=False)

    # Bonus FX Sensitivity CSV (supports Panel 1/4 driver tooltip or callout)
    pd.DataFrame(fx_rows).to_csv(TABLEAU_DATA_DIR / "fx_sensitivity_fy26.csv", index=False)

    print(f"Exported 7 clean Tableau-ready CSVs -> {TABLEAU_DATA_DIR}")


def render_preview_charts(conn, results_map, valuation_summary):
    """Render 300 DPI publication preview charts matching the 4 Tableau panels + Football Field."""
    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    DELIVERABLES_DIR.mkdir(parents=True, exist_ok=True)

    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "axes.spines.top": False,
        "axes.grid": True,
        "grid.alpha": 0.25,
        "grid.linestyle": "--",
    })

    NAVY = "#1B365D"
    TEAL = "#008080"
    AMBER = "#D97706"
    RED = "#C0392B"
    GREEN = "#2E7D32"
    SLATE = "#64748B"

    # --- Chart 1: Panel 1 — Macro & Margin Cycle ---
    df1 = results_map["02_yoy_margin_vs_brent"]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4), dpi=300)
    x = np.arange(len(df1))
    bars = ax1.bar(x, df1["revenue_cr"], width=0.52, color="#B8CCE4", edgecolor=NAVY, linewidth=0.8, label="Revenue (₹ Cr)")
    ax1.set_ylabel("Consolidated Revenue (₹ Cr)", color=NAVY, fontweight="bold")
    ax1.set_ylim(0, 10500)
    ax1.set_xticks(x)
    ax1.set_xticklabels(df1["fiscal_year"], fontweight="bold")
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 180, f"₹{b.get_height():,.0f}", ha="center", va="bottom", fontsize=8, color=NAVY)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    l1, = ax2.plot(x, df1["ebitda_margin_pct"], color=RED, marker="o", linewidth=2.4, label="EBITDA Margin (%)")
    ax2.set_ylabel("EBITDA Margin (%)  |  Brent Crude ($/bbl)", color=RED, fontweight="bold")
    ax2.set_ylim(0, 36)
    for xi, ym in zip(x, df1["ebitda_margin_pct"]):
        ax2.text(xi, ym + 1.1, f"{ym:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=RED)

    # Secondary scaled line for Brent Crude (divide by 3 to plot cleanly alongside margin %, label actual $)
    valid_brent = df1["brent_crude_usd_bbl"].notna()
    x_brent = x[valid_brent]
    brent_vals = df1.loc[valid_brent, "brent_crude_usd_bbl"]
    brent_scaled = brent_vals / 3.0
    l2, = ax2.plot(x_brent, brent_scaled, color=AMBER, marker="s", linestyle="--", linewidth=2.0, label="Brent Crude ($/bbl, EIA FY21–FY25)")
    for xi, bs, b_act in zip(x_brent, brent_scaled, brent_vals):
        offset = -2.4 if xi in (0, 2) else 1.2
        ax2.text(xi, bs + offset, f"${b_act:.0f}", ha="center", fontsize=8, fontweight="bold", color="#9A5300")

    ax2.annotate(
        "Crude cooled $96→$79, yet margins\nfell 16.2%→12.5% (China spread drag)",
        xy=(4, 13.2), xytext=(2.55, 4.2),
        arrowprops=dict(arrowstyle="->", color="#333333", lw=1.2),
        fontsize=8, bbox=dict(boxstyle="round,pad=0.35", facecolor="#FFF8E1", edgecolor=AMBER)
    )
    ax1.set_title("Panel 1: Revenue, EBITDA Margin & Brent Crude — Post-FY23 Spread Compression", fontweight="bold", color=NAVY, pad=10)
    lines = [bars, l1, l2]
    labels = ["Revenue (₹ Cr)", "EBITDA Margin (%)", "Brent Crude ($/bbl, EIA)"]
    ax1.legend(lines, labels, loc="upper left", frameon=True, fontsize=8)
    fig.tight_layout()
    fig.savefig(PREVIEW_DIR / "panel1_macro_margin_cycle.png", dpi=300)
    plt.close(fig)

    # --- Chart 2: Panel 2 — ChemE Segment Mix & CWIP vs ROCE Wave ---
    df2a = results_map["04_segment_profitability_capex"]
    df2b = results_map["01_dupont_roe_roce_trend"]
    fig, (axL, axR) = plt.subplots(1, 2, figsize=(10.5, 4.2), dpi=300)

    # Left: Segment EBIT Margin FY23-FY25
    piv_m = df2a.pivot(index="fiscal_year", columns="segment", values="ebit_margin_pct")
    xf = np.arange(len(piv_m))
    w = 0.35
    b1 = axL.bar(xf - w/2, piv_m["Advanced Intermediates"], w, color=NAVY, label="Advanced Intermediates (~45% Exports)")
    b2 = axL.bar(xf + w/2, piv_m["Phenolics"], w, color=TEAL, label="Phenolics (~4% Exports, >165% Util.)")
    axL.set_xticks(xf)
    axL.set_xticklabels(piv_m.index, fontweight="bold")
    axL.set_ylabel("Segment EBIT Margin (%)", fontweight="bold", color=NAVY)
    axL.set_ylim(0, 23)
    for b in list(b1) + list(b2):
        axL.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, f"{b.get_height():.1f}%", ha="center", fontsize=8, fontweight="bold")
    axL.set_title("Segment EBIT Margin (AR Note 42)", fontweight="bold", color=NAVY)
    axL.legend(fontsize=7.5, loc="upper right")

    # Right: CWIP Buildup vs ROCE
    xr = np.arange(len(df2b))
    bc = axR.bar(xr, df2b["cwip_cr"], width=0.52, color="#FCD34D", edgecolor=AMBER, label="CWIP (₹ Cr)")
    axR.set_xticks(xr)
    axR.set_xticklabels(df2b["fiscal_year"], fontweight="bold")
    axR.set_ylabel("CWIP Balance (₹ Cr)", fontweight="bold", color="#9A5300")
    axR.set_ylim(0, 2300)
    for b in bc:
        axR.text(b.get_x() + b.get_width()/2, b.get_height() + 45, f"₹{b.get_height():,.0f}", ha="center", fontsize=7.5, color="#78350F")
    axR2 = axR.twinx()
    axR2.spines["top"].set_visible(False)
    lr, = axR2.plot(xr, df2b["roce_pct"], color=NAVY, marker="o", linewidth=2.3, label="ROCE (%)")
    axR2.set_ylabel("ROCE (%)", fontweight="bold", color=NAVY)
    axR2.set_ylim(0, 46)
    for xi, yr in zip(xr, df2b["roce_pct"]):
        axR2.text(xi, yr + 1.5, f"{yr:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    axR.set_title("Capex Wave (CWIP ₹220→₹1,828 Cr) vs. ROCE", fontweight="bold", color=NAVY)
    axR.legend([bc, lr], ["CWIP (₹ Cr)", "ROCE (%)"], loc="upper center", fontsize=8)
    fig.suptitle("Panel 2: Chemical Engineering Operations — Segment Mix & Greenfield CWIP Drag", fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout()
    fig.savefig(PREVIEW_DIR / "panel2_segment_cwip_roce.png", dpi=300)
    plt.close(fig)

    # --- Chart 3: Panel 3 — 3-Peer Financial & Credit Comparison ---
    df3 = results_map["05_peer_ratio_stress_screening"]
    peers_only = df3[df3["period_label"] == "FY26 Actual"].set_index("profile").loc[
        ["Vinati Organics", "Deepak Nitrite", "Aarti Industries"]
    ]
    fig, axes = plt.subplots(1, 3, figsize=(10.5, 3.8), dpi=300)
    colors = [GREEN, NAVY, RED]
    short_names = ["Vinati\n(Specialty)", "Deepak\n(Integrated)", "Aarti\n(Levered)"]

    for ax, col, title, fmt, ylim in [
        (axes[0], "ebitda_margin_pct", "EBITDA Margin (%)", "{:.1f}%", 35),
        (axes[1], "roce_pct", "ROCE (%)", "{:.1f}%", 22),
        (axes[2], "net_debt_to_ebitda", "Net Debt / EBITDA (x)", "{:.2f}x", 5.2),
    ]:
        vals = peers_only[col].values
        bars = ax.bar(short_names, vals, color=colors, width=0.55)
        ax.set_title(title, fontweight="bold", color=NAVY)
        ax.set_ylim(0, ylim)
        if col == "net_debt_to_ebitda":
            ax.axhline(4.0, color=RED, linestyle="--", linewidth=1.2, label="4.0x High-Risk Line")
            ax.legend(fontsize=7.5, loc="upper left")
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width()/2, max(v, 0) + ylim*0.03, fmt.format(v), ha="center", fontsize=8.5, fontweight="bold")
    fig.suptitle("Panel 3: Three-Peer Financial & Credit Positioning (FY26 Consolidated)", fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout()
    fig.savefig(PREVIEW_DIR / "panel3_peer_benchmarking.png", dpi=300)
    plt.close(fig)

    # --- Chart 4: Panel 4 — Scenario Credit Stress & Capex Trajectory ---
    df4 = pd.read_sql_query("SELECT * FROM scenario_projections ORDER BY fiscal_year", conn)
    fy_order = ["FY26", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.1), dpi=300)
    style_map = {"Bull": (GREEN, "-o"), "Base": (NAVY, "-s"), "Bear": (RED, "-^")}

    for scen, (col, fmt) in style_map.items():
        sub = df4[df4["scenario"] == scen].set_index("fiscal_year").loc[fy_order]
        ax1.plot(fy_order, sub["net_debt_to_ebitda"], fmt, color=col, linewidth=2.2, label=f"{scen} Case")
        ax2.plot(fy_order, sub["interest_coverage"], fmt, color=col, linewidth=2.2, label=f"{scen} Case")

    ax1.axhline(4.0, color=RED, linestyle="--", linewidth=1.2, alpha=0.8, label="4.0x Stress Threshold")
    ax1.axhline(2.5, color=AMBER, linestyle=":", linewidth=1.2, alpha=0.9, label="2.5x Watch Threshold")
    ax1.set_title("Net Debt / EBITDA Trajectory (FY26–FY31E)", fontweight="bold", color=NAVY)
    ax1.set_ylabel("Net Debt / EBITDA (x)", fontweight="bold")
    ax1.set_ylim(0, 8.5)
    ax1.annotate("Bear Peak: 7.50x", xy=(4, 7.50), xytext=(2.6, 7.6), fontsize=8, fontweight="bold", color=RED)
    ax1.annotate("Base Peak: 3.59x", xy=(3, 3.59), xytext=(2.4, 4.4), fontsize=8, fontweight="bold", color=NAVY)
    ax1.legend(fontsize=7.5, loc="upper left")

    ax2.axhline(1.5, color=RED, linestyle="--", linewidth=1.2, alpha=0.8, label="1.5x Stress Floor")
    ax2.axhline(3.0, color=AMBER, linestyle=":", linewidth=1.2, alpha=0.9, label="3.0x Watch Floor")
    ax2.set_title("Interest Coverage Ratio (EBIT / Interest)", fontweight="bold", color=NAVY)
    ax2.set_ylabel("Interest Coverage (x)", fontweight="bold")
    ax2.set_ylim(0, 17.5)
    ax2.annotate("Bear Min: 0.52x", xy=(4, 0.52), xytext=(3.1, 3.5), arrowprops=dict(arrowstyle="->", color=RED), fontsize=8, fontweight="bold", color=RED)
    ax2.legend(fontsize=7.5, loc="upper right")

    fig.suptitle("Panel 4: Capex Cycle Credit Stress — Base vs. Bull vs. Bear (₹7,875 Cr Capex)", fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout()
    fig.savefig(PREVIEW_DIR / "panel4_scenario_credit_stress.png", dpi=300)
    plt.close(fig)

    # --- Refreshed Valuation Football Field Chart ---
    methods = [
        "52-Week NSE Band",
        "Comps — P/E\n(30.9x–43.4x)",
        "Comps — EV/EBITDA\n(19.7x–24.4x)",
        "DCF — Exit Multiple\n(12x–18x FY31E EBITDA)",
        "DCF — Gordon Growth\n(10%–15% WACC, 3–6% g)",
    ]
    lows = [1280, 1247, 1315, valuation_summary["Base"]["exit_12x"], 156]
    bases = [1662, 1662, 1410, valuation_summary["Base"]["exit_15x"], 404]
    highs = [1904, 1751, 1662, valuation_summary["Base"]["exit_18x"], 1276]
    bar_colors = [SLATE, TEAL, "#2563EB", GREEN, AMBER]

    fig, ax = plt.subplots(figsize=(8.8, 4.3), dpi=300)
    y = np.arange(len(methods))
    for i in range(len(methods)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.48, color=bar_colors[i], alpha=0.82, edgecolor=NAVY)
        ax.plot(bases[i], y[i], "D", color="#FFFFFF", markeredgecolor=NAVY, markersize=7, zorder=5)
        ax.text(lows[i] - 35, y[i], f"₹{lows[i]:,.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color="#222222")
        ax.text(highs[i] + 35, y[i], f"₹{highs[i]:,.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color="#222222")
        ax.text(bases[i], y[i] + 0.31, f"Base: ₹{bases[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(1662, color=RED, linestyle="--", linewidth=1.8, label="Current Market Price (₹1,662)")
    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontweight="bold", fontsize=8.5)
    ax.set_xlim(0, 2250)
    ax.set_xlabel("Implied Equity Value per Share (₹)", fontweight="bold", color=NAVY)
    ax.set_title("Deepak Nitrite Valuation Football Field — Bridging DCF & Peer Comps", fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", frameon=True, fontsize=8.5)
    fig.tight_layout()
    fig.savefig(DELIVERABLES_DIR / "Football_Field_Chart.png", dpi=300)
    fig.savefig(PREVIEW_DIR / "valuation_football_field.png", dpi=300)
    plt.close(fig)
    print(f"Rendered 5 high-resolution preview charts -> {PREVIEW_DIR}")


def main():
    print("Extracting live Base/Bull/Bear scenario & FX numbers from Excel COM...")
    scenario_rows, valuation_summary, fx_rows = extract_live_excel_data(MODEL_PATH)
    print("Building clean 4-table SQLite database...")
    conn = build_sqlite_database(scenario_rows)
    try:
        results_map = run_sql_queries_and_save_snapshot(conn)
        export_tableau_csvs(conn, results_map, valuation_summary, fx_rows)
        render_preview_charts(conn, results_map, valuation_summary)
    finally:
        conn.close()
    print("SQL + Tableau pipeline completed successfully ✅")


if __name__ == "__main__":
    main()
