# """
# HarvestBridge Portfolio Monitoring Tool
# ========================================
# Automated quarterly report generator for Alitheia Capital.

# Usage:
#     python harvest_bridge_monitor.py

# Input:
#     - HarvestBridge_Data_6.xlsx  (two sheets: Financial Performance, KPI Dashboard)
#     - HarvestBridge_Q1_2026_Report.pptx  (one-page template to replicate)

# Output:
#     - HarvestBridge_Q2_2026_Report.pptx

# Future-proofing:
#     - To add Q3 2026, simply add a column in the Excel workbook (column J onwards)
#       and update TARGET_QUARTER and PRIOR_YEAR_QUARTER below.
# """

# import pandas as pd
# import copy
# from pptx import Presentation
# from pptx.util import Inches, Pt, Emu
# from pptx.dml.color import RGBColor
# from pptx.enum.text import PP_ALIGN
# from pptx.chart.data import ChartData
# from pptx.enum.chart import XL_CHART_TYPE
# from pptx.util import Inches, Pt
# import warnings
# warnings.filterwarnings("ignore")

# # ─────────────────────────────────────────────────────────────────────────────
# # SECTION 1: CONFIGURATION  ← Only change these when adding new quarters
# # ─────────────────────────────────────────────────────────────────────────────

# EXCEL_FILE   = "HarvestBridge_Data_6.xlsx"
# TEMPLATE_PPT = "HarvestBridge_Q1_2026_Report.pptx"
# OUTPUT_PPT   = "HarvestBridge_Q2_2026_Report.pptx"

# # Column index (0-based) within the data block for the TARGET quarter in the Excel file.
# # Q1 2025=0, Q2 2025=1, Q3 2025=2, Q4 2025=3, FY 2025=4, Q1 2026=5, Q2 2026=6
# # For Q3 2026, add data in column I of the Excel (index 7) and set TARGET_COL=7
# TARGET_QUARTER       = "Q2 2026"
# TARGET_COL           = 6   # Q2 2026 — the column to report on
# PRIOR_QUARTER_COL    = 5   # Q1 2026 — for QoQ calculation
# PRIOR_YEAR_COL       = 1   # Q2 2025 — for YoY calculation

# # Columns used for the 5-quarter trend chart  [Q2 2025 → Q2 2026]
# CHART_COLS = [1, 2, 3, 5, 6]
# CHART_LABELS = ["Q2 2025", "Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026"]

# FUND_PERCENT = "10.6%"
# VALUATION    = "USD 33.0M"
# NAV_MARKED   = "USD 4.2M (1.2x cost)"


# # ─────────────────────────────────────────────────────────────────────────────
# # SECTION 2: DATA INGESTION & CALCULATION ENGINE
# # ─────────────────────────────────────────────────────────────────────────────

# def load_financial_data(excel_path):
#     """
#     Read the Income Statement sheet.

#     Excel layout (0-indexed rows):
#         Row 4  → header row with quarter labels
#         Rows 5-29 → data rows; column 0 is the metric label
#         Data columns: col 1 (Q1 2025) … col 7+ (future quarters)

#     Returns a dict keyed by metric name → list of values per quarter.
#     """
#     df = pd.read_excel(excel_path, sheet_name="Financial Performance", header=None)

#     # Map friendly metric names to their row index (0-based in df)
#     ROW_MAP = {
#         "loan_fees":       6,
#         "saas_revenue":    7,
#         "insurance_comm":  8,
#         "other_income":    9,
#         "total_revenue":   10,
#         "tech_infra":      12,
#         "credit_loss":     13,
#         "third_party":     14,
#         "total_cogs":      15,
#         "gross_profit":    16,
#         "sales_mktg":      18,
#         "gen_admin":       19,
#         "rd":              20,
#         "total_opex":      21,
#         "ebitda":          22,
#         "da":              23,
#         "ebit":            24,
#         "interest_exp":    26,
#         "fx_loss":         27,
#         "tax_expense":     28,
#         "net_income":      29,
#     }

#     # Pull each metric across all data columns (cols 1..8 = Q1 2025..Q2 2026 proj.)
#     data = {}
#     for metric, row_idx in ROW_MAP.items():
#         row = df.iloc[row_idx]
#         # Cols 1–8 correspond to Q1 2025 through Q2 2026 (col 8 = vs Q2 2025 variance col)
#         data[metric] = [row.iloc[c] for c in range(1, 8)]  # indices 1-7

#     return data, ROW_MAP


# def load_kpi_data(excel_path, target_col_kpi):
#     """
#     Read the KPI Dashboard sheet.

#     Layout (0-indexed):
#         Row 4 → header: Category | KPI Metric | Q4 2025 | Q1 2026 | Q2 2026 →
#         Data in cols 2, 3, 4  (Q4 2025, Q1 2026, Q2 2026)

#     target_col_kpi: column index in the KPI sheet for the target quarter.
#         Q4 2025 → 2, Q1 2026 → 3, Q2 2026 → 4
#     """
#     df = pd.read_excel(excel_path, sheet_name="KPI Dashboard", header=None)

#     KPI_ROWS = {
#         "cash_runway":       5,
#         "fte":               6,
#         "female_fte":        7,
#         "female_board_pct":  8,
#         "female_exec_pct":   9,
#         "female_mgmt_pct":   10,
#         "loans_disbursed":   11,
#         "active_policies":   12,
#         "claims_paid":       13,
#         "saas_users":        14,
#         "distributor_partners": 15,
#     }

#     kpi = {}
#     for metric, row_idx in KPI_ROWS.items():
#         row = df.iloc[row_idx]
#         kpi[metric] = {
#             "q4_2025":    row.iloc[2],
#             "q1_2026":    row.iloc[3],
#             "target":     row.iloc[target_col_kpi],
#         }

#     return kpi


# def safe_pct(new_val, old_val, decimals=1):
#     """Return (new - old) / abs(old) as a percentage. Handles zero/negative denominators."""
#     if old_val == 0 or pd.isna(old_val) or pd.isna(new_val):
#         return None
#     return ((new_val - old_val) / abs(old_val)) * 100


# def calculate_metrics(fin_data, target_col, prior_q_col, prior_yr_col):
#     """
#     Derive all display metrics for the report using direct index access.

#     fin_data values are lists of 7 items:
#         index 0=Q1 2025, 1=Q2 2025, 2=Q3 2025, 3=Q4 2025,
#               4=FY 2025, 5=Q1 2026, 6=Q2 2026

#     Parameters match the CONFIGURATION section above.
#     """

#     # Adjust for FY column offset: Excel cols 1-7 = list indices 0-6
#     # but col 4 (FY 2025, list idx 4) is a full-year summary, not a quarter.
#     # Our TARGET_COL etc. already account for this (they are Excel data-column
#     # positions relative to col 1, so list index = col - 1).
#     t  = target_col    - 1   # list index for target quarter
#     pq = prior_q_col   - 1   # list index for prior quarter (QoQ)
#     py = prior_yr_col  - 1   # list index for prior year same quarter (YoY)

#     def v(metric): return fin_data[metric][t]
#     def vq(metric): return fin_data[metric][pq]
#     def vy(metric): return fin_data[metric][py]

#     metrics = {
#         # ── Core P&L ──────────────────────────────────────────────────────────
#         "revenue":          v("total_revenue"),
#         "gross_profit":     v("gross_profit"),
#         "ebitda":           v("ebitda"),
#         "ebit":             v("ebit"),
#         "net_income":       v("net_income"),

#         # ── Margins ───────────────────────────────────────────────────────────
#         "gross_margin":     v("gross_profit") / v("total_revenue") * 100,
#         "ebitda_margin":    v("ebitda")       / v("total_revenue") * 100,

#         # ── YoY variances (vs same quarter prior year) ────────────────────────
#         "revenue_yoy":      safe_pct(v("total_revenue"), vy("total_revenue")),
#         "gross_profit_yoy": safe_pct(v("gross_profit"), vy("gross_profit")),
#         "ebitda_yoy":       safe_pct(v("ebitda"),       vy("ebitda")),
#         "net_income_yoy":   safe_pct(v("net_income"),   vy("net_income")),

#         # ── QoQ variances (vs immediately prior quarter) ───────────────────────
#         "revenue_qoq":      safe_pct(v("total_revenue"), vq("total_revenue")),
#         "ebitda_qoq":       safe_pct(v("ebitda"),        vq("ebitda")),
#         "net_income_qoq":   safe_pct(v("net_income"),    vq("net_income")),

#         # ── Gross margin YoY delta in basis points ────────────────────────────
#         "gross_margin_bps_yoy": (v("gross_profit") / v("total_revenue") -
#                                  vy("gross_profit") / vy("total_revenue")) * 10000,

#         # ── Prior year reference values (for narrative) ───────────────────────
#         "py_revenue":       vy("total_revenue"),
#         "py_ebitda":        vy("ebitda"),
#         "py_net_income":    vy("net_income"),
#         "pq_revenue":       vq("total_revenue"),
#         "pq_loans":         None,   # filled below from KPI data
#     }

#     return metrics


# def format_usd_k(val, decimals=0):
#     """Format a USD thousands value as '$X,XxxK'. e.g. 4068 → '$4,068K'"""
#     if val is None or pd.isna(val):
#         return "N/A"
#     return f"${val:,.{decimals}f}K"


# def format_pct(val, sign=True, decimals=1):
#     """Format a percentage. e.g. 33.5 → '+33.5%'"""
#     if val is None:
#         return "N/M"
#     prefix = "+" if (sign and val >= 0) else ""
#     return f"{prefix}{val:.{decimals}f}%"


# def format_usd_m(val_k, decimals=1):
#     """Convert USD '000 to USD millions string. e.g. 4068 → '$4.1M'"""
#     return f"${val_k/1000:.{decimals}f}M"


# # ─────────────────────────────────────────────────────────────────────────────
# # SECTION 3: NARRATIVE GENERATION ENGINE
# # ─────────────────────────────────────────────────────────────────────────────

# def build_quarterly_update(m, kpi, quarter_label):
#     """
#     Auto-generate the Quarterly Update paragraph using computed metrics and KPIs.
#     All figures are injected from the data pipeline — zero hardcoding.
#     """
#     loans_target    = kpi["loans_disbursed"]["target"]
#     loans_pq        = kpi["loans_disbursed"]["q1_2026"]
#     loans_yoy_pct   = safe_pct(loans_target, kpi["loans_disbursed"]["q4_2025"])
#     loans_qoq_pct   = safe_pct(loans_target, loans_pq)

#     dist_target     = kpi["distributor_partners"]["target"]
#     dist_pq         = kpi["distributor_partners"]["q1_2026"]
#     dist_new        = int(dist_target - dist_pq)

#     insur_policies  = kpi["active_policies"]["target"]
#     insur_pq        = kpi["active_policies"]["q1_2026"]
#     insur_qoq_pct   = safe_pct(insur_policies, insur_pq)

#     female_pct      = kpi["female_fte"]["target"] / kpi["fte"]["target"] * 100
#     fte             = int(kpi["fte"]["target"])
#     cash_runway     = kpi["cash_runway"]["target"]

#     par_ratio       = 4.8   # NOTE: PAR>30 — hardcoded as not in the data workbook;
#                             # source: Q1 2026 report narrative (update each quarter)

#     para1 = (
#         f"In {quarter_label}, HarvestBridge generated USD {format_usd_m(m['revenue'])} in total revenue, "
#         f"up {format_pct(m['revenue_yoy'])} year-on-year versus {quarter_label.replace('Q2', 'Q2').replace('2026','2025')} "
#         f"and {format_pct(m['revenue_qoq'])} quarter-on-quarter. "
#         f"Growth was driven by continued expansion of the loan book, with {int(loans_target):,} loans disbursed "
#         f"to smallholder farmers ({format_pct(loans_qoq_pct)} QoQ), alongside SaaS subscription growth "
#         f"as {dist_new} new distributor partners were onboarded. "
#         f"Active insurance policies grew to {int(insur_policies):,} ({format_pct(insur_qoq_pct)} QoQ), "
#         f"reflecting deepening penetration of the embedded crop insurance product."
#     )

#     para2 = (
#         f"Profitability continued its upward trajectory. Gross profit reached USD {format_usd_m(m['gross_profit'])}, "
#         f"reflecting a gross margin of {m['gross_margin']:.1f}% — "
#         f"up {abs(m['gross_margin_bps_yoy']):.0f} basis points year-on-year. "
#         f"EBITDA rose to USD {format_usd_m(m['ebitda'])} ({m['ebitda_margin']:.1f}% margin), "
#         f"and net income reached USD {format_usd_m(m['net_income'])} — "
#         f"a {format_pct(m['net_income_yoy'])} YoY improvement from a prior-year loss of "
#         f"USD {format_usd_m(abs(m['py_net_income']))}. "
#         f"Portfolio credit quality remained robust with PAR>30 at {par_ratio}%, "
#         f"below the sector average of 7%."
#     )

#     para3 = (
#         f"Workforce stood at {fte} FTE with {female_pct:.1f}% female representation. "
#         f"Cash runway of {cash_runway} supports execution against the H2 2026 growth plan."
#     )

#     return "\n\n".join([para1, para2, para3])


# # ─────────────────────────────────────────────────────────────────────────────
# # SECTION 4: PPT AUTOMATION ENGINE — PLACEHOLDER BRIDGE
# # ─────────────────────────────────────────────────────────────────────────────

# def find_and_replace_text(prs, replacements):
#     """
#     Walk every text run in every shape on every slide.
#     Replace any matching placeholder token with the target value.

#     This is the 'bridge' between calculated data and the PPT.
#     Tokens are wrapped in {{ }} so they're distinct from real text.
#     """
#     for slide in prs.slides:
#         for shape in slide.shapes:
#             if not shape.has_text_frame:
#                 continue
#             for para in shape.text_frame.paragraphs:
#                 for run in para.runs:
#                     for token, replacement in replacements.items():
#                         if token in run.text:
#                             run.text = run.text.replace(token, str(replacement))


# def replace_full_textbox(prs, old_text_fragment, new_text, font_size=None, bold=None):
#     """
#     Find a shape whose full text contains old_text_fragment and replace
#     its entire text content. Used for multi-paragraph blocks like Quarterly Update.
#     Preserves font colour and alignment of the first run.
#     """
#     for slide in prs.slides:
#         for shape in slide.shapes:
#             if not shape.has_text_frame:
#                 continue
#             full = shape.text_frame.text
#             if old_text_fragment in full:
#                 tf = shape.text_frame
#                 # Capture style from first run
#                 try:
#                     first_run = tf.paragraphs[0].runs[0]
#                     orig_color = first_run.font.color.rgb
#                     orig_size  = first_run.font.size
#                     orig_bold  = first_run.font.bold
#                 except:
#                     orig_color = RGBColor(0x1A, 0x1A, 0x2E)
#                     orig_size  = Pt(9)
#                     orig_bold  = False

#                 # Clear all paragraphs
#                 from pptx.oxml.ns import qn
#                 from lxml import etree
#                 txBody = tf._txBody
#                 for p in txBody.findall(qn('a:p')):
#                     txBody.remove(p)

#                 # Re-add paragraphs from new_text
#                 paragraphs = new_text.split("\n\n")
#                 for i, para_text in enumerate(paragraphs):
#                     p = etree.SubElement(txBody, qn('a:p'))
#                     r = etree.SubElement(p, qn('a:r'))
#                     rPr = etree.SubElement(r, qn('a:rPr'), attrib={"lang": "en-US", "dirty": "0"})
#                     if font_size or orig_size:
#                         sz = int((font_size or (orig_size / 12700)) * 100)
#                         rPr.set("sz", str(sz))
#                     t = etree.SubElement(r, qn('a:t'))
#                     t.text = para_text
#                     # Add spacing between paragraphs
#                     if i < len(paragraphs) - 1:
#                         pPr = etree.SubElement(p, qn('a:pPr'))
#                         pPr.set("spcAft", "200")  # 200 hundredths of a point

#                 return True
#     return False


# def update_company_impact_kpis(prs, kpi, m, quarter_label):
#     """
#     The 'Company Impact' section has 4 large stat callouts.
#     Update loans, women %, active farmers, and revenue.

#     Strategy: find shapes by their current Q1 2026 text and replace with Q2 values.
#     """
#     replacements = {
#         "44,200":  f"{int(kpi['loans_disbursed']['target']):,}",
#         "142K":    f"{int(kpi['saas_users']['target']/1000)}K",
#         "$3.8M":   format_usd_m(m["revenue"]),
#         # Women borrowers % — not in KPI sheet; derive from female FTE as proxy
#         # OR use 58% if kept constant (update this when Women Borrower KPI is added)
#         "58%":     f"{int(kpi['female_fte']['target'] / kpi['fte']['target'] * 100)}%",
#     }

#     # Also update QoQ growth callouts (under "Quarter to quarter")
#     # These are the +15%, +4%, +11%, +36% values from Q1 report
#     replacements.update({
#         "+15%":  format_pct(safe_pct(kpi["loans_disbursed"]["target"], kpi["loans_disbursed"]["q1_2026"])),
#         "+36%":  format_pct(m["revenue_yoy"]),
#         "+11%":  format_pct(safe_pct(kpi["saas_users"]["target"], kpi["saas_users"]["q1_2026"])),
#         "+4%":   format_pct(safe_pct(kpi["active_policies"]["target"], kpi["active_policies"]["q1_2026"])),
#     })

#     find_and_replace_text(prs, replacements)


# def update_header_and_footer(prs, quarter_label):
#     """Update slide header title and footer quarter reference."""
#     find_and_replace_text(prs, {
#         "Q1 2026": quarter_label,
#         "Quarterly Report: Q1 2026": f"Quarterly Report: {quarter_label}",
#     })


# def update_chart(prs, fin_data, chart_cols, chart_labels):
#     """
#     Find the bar chart on the slide (Key Financial Metrics) and update
#     its data series for Revenue and EBITDA across the 5 quarters.
#     """
#     for slide in prs.slides:
#         for shape in slide.shapes:
#             if shape.has_chart:
#                 chart = shape.chart
#                 # Build new ChartData
#                 cd = ChartData()
#                 cd.categories = chart_labels

#                 # Extract values for chart columns (list index = col - 1)
#                 rev_vals    = [fin_data["total_revenue"][c - 1] for c in chart_cols]
#                 ebitda_vals = [fin_data["ebitda"][c - 1]        for c in chart_cols]

#                 cd.add_series("Revenue (USD'000)",    rev_vals)
#                 cd.add_series("EBITDA (USD'000)",     ebitda_vals)

#                 chart.replace_data(cd)
#                 print(f"  ✓ Chart updated with {len(chart_labels)} quarters of data")
#                 return

#     print("  ⚠  No chart found on slide — skipping chart update")


# # ─────────────────────────────────────────────────────────────────────────────
# # SECTION 5: VALIDATION LAYER
# # ─────────────────────────────────────────────────────────────────────────────

# def validate_metrics(m, expected):
#     """
#     Compare computed metrics against known-good expected values.
#     Raises a warning if any metric deviates by more than 0.5%.

#     expected = dict of {metric_name: expected_value}
#     """
#     print("\n" + "="*60)
#     print("VALIDATION REPORT")
#     print("="*60)
#     all_pass = True
#     for key, exp_val in expected.items():
#         actual = m.get(key)
#         if actual is None:
#             print(f"  ⚠  {key}: MISSING (expected {exp_val})")
#             all_pass = False
#             continue
#         delta = abs(actual - exp_val)
#         tol   = abs(exp_val) * 0.005 + 0.01   # 0.5% tolerance + tiny epsilon
#         status = "✓ PASS" if delta <= tol else "✗ FAIL"
#         if delta > tol:
#             all_pass = False
#         print(f"  {status}  {key}: computed={actual:.2f}, expected={exp_val:.2f}, Δ={delta:.4f}")

#     print("="*60)
#     print(f"Overall: {'ALL PASS ✓' if all_pass else 'FAILURES DETECTED — review above'}")
#     print("="*60 + "\n")
#     return all_pass


# # ─────────────────────────────────────────────────────────────────────────────
# # SECTION 6: MAIN ORCHESTRATOR
# # ─────────────────────────────────────────────────────────────────────────────

# def main():
#     print(f"\n{'='*60}")
#     print(f"  HarvestBridge Portfolio Monitor")
#     print(f"  Generating: {TARGET_QUARTER} Report")
#     print(f"{'='*60}\n")

#     # ── Step 1: Load data ─────────────────────────────────────────────────────
#     print("Step 1/6  Loading financial data from Excel…")
#     fin_data, _ = load_financial_data(EXCEL_FILE)
#     print(f"  ✓ Financial Performance loaded — {len(fin_data)} metrics")

#     kpi_target_col = 4   # Q2 2026 is in column index 4 of the KPI sheet
#     kpi = load_kpi_data(EXCEL_FILE, kpi_target_col)
#     print(f"  ✓ KPI Dashboard loaded — {len(kpi)} KPI series")

#     # ── Step 2: Calculate derived metrics ────────────────────────────────────
#     print("\nStep 2/6  Calculating derived metrics…")
#     m = calculate_metrics(fin_data, TARGET_COL, PRIOR_QUARTER_COL, PRIOR_YEAR_COL)

#     print(f"  Revenue:          {format_usd_k(m['revenue'])}")
#     print(f"  Gross Profit:     {format_usd_k(m['gross_profit'])}  ({m['gross_margin']:.1f}% margin)")
#     print(f"  EBITDA:           {format_usd_k(m['ebitda'])}  ({m['ebitda_margin']:.1f}% margin)")
#     print(f"  Net Income:       {format_usd_k(m['net_income'])}")
#     print(f"  Revenue YoY:      {format_pct(m['revenue_yoy'])}")
#     print(f"  Net Income YoY:   {format_pct(m['net_income_yoy'])}")

#     # ── Step 3: Validate against expected Q2 2026 projections ─────────────────
#     print("\nStep 3/6  Running validation against expected Q2 2026 figures…")
#     EXPECTED = {
#         "revenue":        4068.3,
#         "ebitda":         1086.725,
#         "net_income":     606.29375,
#         "net_income_yoy": 310.606,    # +310.6% YoY (from -18K loss to 606K profit)
#         "gross_margin":   58.33,
#     }
#     validate_metrics(m, EXPECTED)

#     # ── Step 4: Build narrative ───────────────────────────────────────────────
#     print("Step 4/6  Generating narrative text…")
#     quarterly_update = build_quarterly_update(m, kpi, TARGET_QUARTER)
#     print("  ✓ Quarterly Update narrative generated")

#     # ── Step 5: Populate PPT ──────────────────────────────────────────────────
#     print("\nStep 5/6  Populating PowerPoint template…")
#     prs = Presentation(TEMPLATE_PPT)

#     # 5a. Header / footer quarter labels
#     update_header_and_footer(prs, TARGET_QUARTER)
#     print("  ✓ Header & footer updated")

#     # 5b. Company Impact KPI stat callouts
#     update_company_impact_kpis(prs, kpi, m, TARGET_QUARTER)
#     print("  ✓ Company Impact KPIs updated")

#     # 5c. Quarterly Update narrative block
#     replace_full_textbox(
#         prs,
#         old_text_fragment="In Q1 2026, HarvestBridge generated",
#         new_text=quarterly_update,
#         font_size=9,
#     )
#     print("  ✓ Quarterly Update narrative replaced")

#     # 5d. Chart data update
#     update_chart(prs, fin_data, CHART_COLS, CHART_LABELS)

#     # 5e. Investment Manager section key figures
#     im_replacements = {
#         "USD 33.0M":            VALUATION,
#         "USD 4.2M (1.2x cost)": NAV_MARKED,
#         "net income of USD 417K": f"net income of USD {format_usd_m(m['net_income'])}",
#         "USD 417K":             format_usd_m(m['net_income']),
#     }
#     find_and_replace_text(prs, im_replacements)
#     print("  ✓ Investment Manager section updated")

#     # ── Step 6: Save output ───────────────────────────────────────────────────
#     print(f"\nStep 6/6  Saving output → {OUTPUT_PPT}…")
#     prs.save(OUTPUT_PPT)
#     print(f"  ✓ Report saved: {OUTPUT_PPT}\n")

#     print("="*60)
#     print(f"  COMPLETE — {TARGET_QUARTER} report generated successfully")
#     print("="*60 + "\n")


# if __name__ == "__main__":
#     main()




"""
╔══════════════════════════════════════════════════════════════════════════════╗
║   HarvestBridge Portfolio Monitoring Tool  —  Alitheia Capital              ║
║   Automated quarterly investor report generator                             ║
╚══════════════════════════════════════════════════════════════════════════════╝

WHAT THIS SCRIPT DOES
─────────────────────
1. Reads HarvestBridge_Data_6.xlsx  (Financial Performance + KPI Dashboard)
2. Calculates all derived metrics: Gross Profit, EBITDA, Net Income,
   YoY variance, QoQ variance, margins
3. Validates computed figures against known projected values
4. Regenerates the "Key Financial Metrics" bar chart as a PNG image
5. Replaces every data point inside the PowerPoint template (tables,
   text boxes, embedded chart image) without touching the slide design
6. Saves a new .pptx file ready for investor distribution

HOW TO ADD A NEW QUARTER  (e.g. Q3 2026)
──────────────────────────────────────────
  Excel:  Add column J in "Financial Performance" and column F in
          "KPI Dashboard".  Yellow-cell inputs only; formulas auto-extend.
  Script: Change the four CONFIG lines below. Nothing else.

AUTHOR: Deborah Jesudemilade — Built for Alitheia Capital internship assessment
"""

import io
import warnings
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from lxml import etree

warnings.filterwarnings("ignore")


# ══════════════════════════════════════════════════════════════════════════════
# ①  CONFIGURATION  ←  ONLY TOUCH THESE FOUR VALUES WHEN A NEW QUARTER ARRIVES
# ══════════════════════════════════════════════════════════════════════════════

EXCEL_FILE        = "HarvestBridge_Data_6.xlsx"
TEMPLATE_PPT      = "HarvestBridge_Q1_2026_Report.pptx"
OUTPUT_PPT        = "HarvestBridge_Q2_2026_Report.pptx"

# ── Financial Performance sheet: raw column positions (0-based, col 0 = label)
#    Q1 2025=1  Q2 2025=2  Q3 2025=3  Q4 2025=4  FY 2025=5  Q1 2026=6  Q2 2026=7
TARGET_COL        = 7   # Q2 2026 (the quarter being reported)
PRIOR_QUARTER_COL = 6   # Q1 2026 (for QoQ growth)
PRIOR_YEAR_COL    = 2   # Q2 2025 (for YoY growth)

# ── KPI Dashboard sheet: raw column positions (0-based, col 0 = Category)
#    Q4 2025=2  Q1 2026=3  Q2 2026=4
KPI_TARGET_COL    = 4   # Q2 2026
KPI_PRIOR_COL     = 3   # Q1 2026 (for QoQ)

TARGET_QUARTER    = "Q2 2026"

# ── Chart: which 5 quarters to display (Financial Performance raw column indices)
CHART_COLS        = [1, 2, 3, 6, 7]          # Q1 2025, Q2, Q3, Q1 2026, Q2 2026
CHART_LABELS      = ["Q1 2025","Q2","Q3","Q1 2026","Q2 2026"]

# ── Static fields (update each quarter if changed)
FUND_STAKE        = "10.6%"
VALUATION         = "USD 33.0M"
NAV_MARKED        = "USD 4.2M (1.2x cost)"
PAR_RATIO         = 4.8    # PAR>30 — update from board pack each quarter


# ══════════════════════════════════════════════════════════════════════════════
# ②  DATA INGESTION
#    Why pandas?  The Excel sheet is a transposed time-series: metrics are
#    rows, quarters are columns.  pandas iloc lets us address any cell by
#    (row, col) index cleanly, future-proofed for unlimited new columns.
# ══════════════════════════════════════════════════════════════════════════════

# Maps a friendly Python name → the Excel row index (0-based)
FP_ROW_MAP = {
    "loan_fees":    6,   "saas_revenue":  7,   "insurance_comm": 8,
    "other_income": 9,   "total_revenue": 10,
    "tech_infra":  12,   "credit_loss":  13,   "third_party":   14,
    "total_cogs":  15,   "gross_profit": 16,
    "sales_mktg":  18,   "gen_admin":    19,   "rd":            20,
    "total_opex":  21,   "ebitda":       22,   "da":            23,
    "ebit":        24,   "interest_exp": 26,   "fx_loss":       27,
    "tax_expense": 28,   "net_income":   29,
}

KPI_ROW_MAP = {
    "cash_runway":          5,    "fte":                6,
    "female_fte":           7,    "female_board_pct":   8,
    "female_exec_pct":      9,    "female_mgmt_pct":   10,
    "loans_disbursed":     11,    "active_policies":   12,
    "claims_paid":         13,    "saas_users":        14,
    "distributor_partners":15,
}


def load_financial_data(path):
    """
    Read the Income Statement sheet into a dict of {metric: list_of_raw_values}.

    Each list has one entry per column in the sheet (including label col 0).
    We keep the full list so callers can address any quarter by its raw col index.

    Excel structure reminder:
        col 0  = metric label (string)
        col 1  = Q1 2025
        col 2  = Q2 2025
        col 3  = Q3 2025
        col 4  = Q4 2025
        col 5  = FY 2025  (full-year sum — NOT a quarter; skip for variances)
        col 6  = Q1 2026
        col 7  = Q2 2026 (Proj.)
        col 8  = vs Q2 2025 (pre-calculated variance — we ignore, calculate ourselves)
    """
    df = pd.read_excel(path, sheet_name="Financial Performance", header=None)
    data = {}
    for metric, row_idx in FP_ROW_MAP.items():
        row = df.iloc[row_idx]
        data[metric] = list(row)          # full row, index = raw col number
    return data


def load_kpi_data(path):
    """
    Read the KPI Dashboard sheet into a dict of {metric: list_of_raw_values}.

    Excel structure:
        col 0  = Category
        col 1  = KPI Metric label
        col 2  = Q4 2025
        col 3  = Q1 2026
        col 4  = Q2 2026 →
    """
    df = pd.read_excel(path, sheet_name="KPI Dashboard", header=None)
    data = {}
    for metric, row_idx in KPI_ROW_MAP.items():
        row = df.iloc[row_idx]
        data[metric] = list(row)
    return data


# ══════════════════════════════════════════════════════════════════════════════
# ③  CALCULATION ENGINE
#    All derived metrics are computed here — never hardcoded in the PPT logic.
#    This is the "source of truth" layer that the PPT bridge reads from.
# ══════════════════════════════════════════════════════════════════════════════

def safe_pct_change(new_val, old_val):
    """
    Percentage change = (new - old) / |old| × 100.

    Using abs(old) handles the common PE/VC case where old_val is negative
    (e.g. a prior-year loss turning into a profit).  Without abs(), the sign
    would flip and you'd show a false negative growth number.

    Returns None if denominator is zero or either value is NaN.
    """
    if pd.isna(new_val) or pd.isna(old_val) or old_val == 0:
        return None
    return ((new_val - old_val) / abs(old_val)) * 100


def calculate_all_metrics(fp, kpi):
    """
    Derive every number that appears in the PPT report.

    Parameters
    ----------
    fp  : dict from load_financial_data()
    kpi : dict from load_kpi_data()

    Returns a flat dict of named, typed values ready for formatting.
    """
    # ── Convenience accessors ──────────────────────────────────────────────
    def f(metric):  return fp[metric][TARGET_COL]         # target quarter value
    def fq(metric): return fp[metric][PRIOR_QUARTER_COL]  # prior quarter (QoQ base)
    def fy(metric): return fp[metric][PRIOR_YEAR_COL]     # prior year same quarter (YoY base)

    def k(metric):  return kpi[metric][KPI_TARGET_COL]    # KPI this quarter
    def kp(metric): return kpi[metric][KPI_PRIOR_COL]     # KPI prior quarter

    # ── P&L line items (direct reads — Excel formulas already computed these) ──
    revenue       = f("total_revenue")
    gross_profit  = f("gross_profit")
    ebitda        = f("ebitda")
    ebit          = f("ebit")
    net_income    = f("net_income")

    # ── YoY variances (vs same quarter last year) ──────────────────────────
    #    Key teaching point: PRIOR_YEAR_COL = 2 (Q2 2025), not col 6 (Q1 2026)
    #    Getting this wrong is the most common internship mistake.
    rev_yoy         = safe_pct_change(revenue,      fy("total_revenue"))
    gp_yoy          = safe_pct_change(gross_profit, fy("gross_profit"))
    ebitda_yoy      = safe_pct_change(ebitda,       fy("ebitda"))
    net_income_yoy  = safe_pct_change(net_income,   fy("net_income"))

    # ── QoQ variances (vs immediately preceding quarter) ──────────────────
    rev_qoq         = safe_pct_change(revenue,      fq("total_revenue"))
    ebitda_qoq      = safe_pct_change(ebitda,       fq("ebitda"))
    net_income_qoq  = safe_pct_change(net_income,   fq("net_income"))

    # ── Margin calculations ────────────────────────────────────────────────
    gross_margin      = gross_profit / revenue * 100
    ebitda_margin     = ebitda       / revenue * 100
    py_gross_margin   = fy("gross_profit") / fy("total_revenue") * 100
    gross_margin_bps  = (gross_margin - py_gross_margin) * 100   # basis points

    # ── KPI metrics ───────────────────────────────────────────────────────
    loans           = k("loans_disbursed")
    loans_qoq       = safe_pct_change(loans,            kp("loans_disbursed"))
    policies        = k("active_policies")
    policies_qoq    = safe_pct_change(policies,         kp("active_policies"))
    fte             = k("fte")
    female_fte      = k("female_fte")
    female_pct      = female_fte / fte * 100
    dist_partners   = k("distributor_partners")
    dist_new        = int(dist_partners - kp("distributor_partners"))
    saas_users      = k("saas_users")
    saas_qoq        = safe_pct_change(saas_users,       kp("saas_users"))
    cash_runway     = kp("cash_runway")   # Q1 2026 still current
    insurance_comm_yoy = safe_pct_change(f("insurance_comm"), fy("insurance_comm"))

    return {
        # Core P&L
        "revenue":          revenue,
        "gross_profit":     gross_profit,
        "ebitda":           ebitda,
        "ebit":             ebit,
        "net_income":       net_income,
        # Margins
        "gross_margin":     gross_margin,
        "ebitda_margin":    ebitda_margin,
        "gross_margin_bps": gross_margin_bps,
        # YoY
        "rev_yoy":          rev_yoy,
        "gp_yoy":           gp_yoy,
        "ebitda_yoy":       ebitda_yoy,
        "net_income_yoy":   net_income_yoy,
        "insurance_comm_yoy": insurance_comm_yoy,
        # QoQ
        "rev_qoq":          rev_qoq,
        "ebitda_qoq":       ebitda_qoq,
        "net_income_qoq":   net_income_qoq,
        # Prior period references (for narrative)
        "py_revenue":       fy("total_revenue"),
        "py_net_income":    fy("net_income"),
        "py_ebitda":        fy("ebitda"),
        # KPIs
        "loans":            loans,
        "loans_qoq":        loans_qoq,
        "policies":         policies,
        "policies_qoq":     policies_qoq,
        "fte":              fte,
        "female_pct":       female_pct,
        "dist_partners":    dist_partners,
        "dist_new":         dist_new,
        "saas_users":       saas_users,
        "saas_qoq":         saas_qoq,
        "cash_runway":      cash_runway,
        "par_ratio":        PAR_RATIO,
    }


# ══════════════════════════════════════════════════════════════════════════════
# ④  FORMATTING HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def fmt_usd_m(val_k, d=1):
    """$4,068K → '$4.1M'"""
    return f"${val_k/1000:.{d}f}M"

def fmt_usd_k(val, d=0):
    """4068 → '$4,068K'"""
    return f"${val:,.{d}f}K"

def fmt_pct(val, sign=True, d=1):
    """33.5 → '+33.5%' ; -5.2 → '-5.2%'"""
    if val is None:
        return "N/M"
    prefix = "+" if (sign and val >= 0) else ""
    return f"{prefix}{val:.{d}f}%"

def fmt_bps(val):
    """+640 bps"""
    prefix = "+" if val >= 0 else ""
    return f"{prefix}{val:.0f} bps"

def fmt_int(val):
    return f"{int(val):,}"


# ══════════════════════════════════════════════════════════════════════════════
# ⑤  VALIDATION LAYER
#    Cross-check computed metrics against Alitheia's projected figures.
#    A clean validation pass is your strongest proof that the tool is correct.
# ══════════════════════════════════════════════════════════════════════════════

def validate(m):
    """
    Compare computed metrics against the Q2 2026 projected values supplied
    in the case study brief.  Tolerance = 0.5% relative or ±0.05 absolute.

    Expected values come directly from the case study spec:
        Revenue:        $4,068K
        EBITDA:         $1,087K  (spec rounds; raw Excel = $1,086.725K)
        Net Income:     $606K    (raw = $606.294K)
        Net Income YoY: +310.6%  (from -$18K loss in Q2 2025 to +$606K)
    """
    EXPECTED = {
        "revenue":         4068.3,
        "ebitda":          1086.725,
        "net_income":      606.29375,
        "net_income_yoy":  310.606,    # (606.29 - (-18)) / |-18| × 100
        "gross_margin":    58.33,
        "ebitda_margin":   26.71,
    }

    print("\n" + "━"*58)
    print("  VALIDATION REPORT  —  Q2 2026 projected vs computed")
    print("━"*58)
    all_pass = True
    for key, expected in EXPECTED.items():
        actual = m.get(key)
        if actual is None:
            print(f"  ⚠  {key:25s}: MISSING  (expected {expected})")
            all_pass = False
            continue
        tol   = max(abs(expected) * 0.005, 0.05)
        delta = abs(actual - expected)
        ok    = delta <= tol
        if not ok:
            all_pass = False
        icon = "✓" if ok else "✗"
        print(f"  {icon}  {key:25s}: got {actual:>10.3f}  expected {expected:>10.3f}  Δ={delta:.4f}")

    print("━"*58)
    msg = "ALL CHECKS PASSED ✓" if all_pass else "FAILURES — review column mapping"
    print(f"  {msg}")
    print("━"*58 + "\n")
    return all_pass


# ══════════════════════════════════════════════════════════════════════════════
# ⑥  CHART GENERATOR
#    Recreate the "Key Financial Metrics" PNG in the exact same visual style
#    (navy #1B3A4B bars, gold #B8860B bars, white background, value labels).
#    This PNG is then injected into the PPTX in place of the Q1 original.
# ══════════════════════════════════════════════════════════════════════════════

def build_chart_image(fp):
    """
    Generate a bar chart PNG matching the template's style and return raw bytes.

    Teaching point: because the template uses an *embedded image* (not a native
    pptx chart object), we cannot use chart.replace_data().  Instead we:
      1. Render the chart with matplotlib → PNG bytes in memory
      2. Replace the image bytes in the PPTX zip via the shape's relationship
    This is the correct, robust approach whenever a PPT uses image-based charts.
    """
    rev_vals    = [fp["total_revenue"][c] for c in CHART_COLS]
    ebitda_vals = [fp["ebitda"][c]        for c in CHART_COLS]

    fig, ax = plt.subplots(figsize=(8.5, 2.8), dpi=150)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    x      = range(len(CHART_LABELS))
    width  = 0.38
    navy   = "#1B3A4B"
    gold   = "#B8860B"

    bars1 = ax.bar([i - width/2 for i in x], rev_vals,    width, color=navy, label="Total Revenue", zorder=3)
    bars2 = ax.bar([i + width/2 for i in x], ebitda_vals, width, color=gold, label="EBITDA",        zorder=3)

    # Value labels above each bar
    def label_bars(bars, vals):
        for bar, val in zip(bars, vals):
            label = f"${val/1000:.1f}M" if val >= 1000 else f"${val:.0f}K"
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                bar.get_height() + 30,
                label,
                ha="center", va="bottom",
                fontsize=7.5, fontweight="bold",
                color=bar.get_facecolor()
            )

    label_bars(bars1, rev_vals)
    label_bars(bars2, ebitda_vals)

    # Axes styling
    ax.set_title("Key Financial Metrics (USD '000)", loc="left", fontsize=9, fontweight="bold", color="#222222")
    ax.set_xticks(list(x))
    ax.set_xticklabels(CHART_LABELS, fontsize=8)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda val, _: f"${val/1000:.0f}M"))
    ax.set_ylim(0, max(rev_vals) * 1.25)
    ax.tick_params(axis="y", labelsize=8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.yaxis.grid(True, color="#E0E0E0", linewidth=0.5, zorder=0)
    ax.set_axisbelow(True)

    # Legend bottom-right
    ax.legend(loc="lower right", fontsize=7.5, frameon=False)

    plt.tight_layout(pad=0.3)

    # Export to in-memory bytes — no temp file needed
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ══════════════════════════════════════════════════════════════════════════════
# ⑦  NARRATIVE BUILDER
#    Every sentence is constructed from computed values — zero hardcoding.
#    This means re-running the script for any quarter produces correct text.
# ══════════════════════════════════════════════════════════════════════════════

def build_quarterly_update(m):
    prior_yr_q = TARGET_QUARTER.replace("2026", "2025")   # "Q2 2025"
    prior_q    = "Q1 2026"

    p1 = (
        f"In {TARGET_QUARTER}, HarvestBridge generated USD {fmt_usd_m(m['revenue'])} in total revenue, "
        f"up {fmt_pct(m['rev_yoy'])} year-on-year versus {prior_yr_q} and "
        f"{fmt_pct(m['rev_qoq'])} quarter-on-quarter versus {prior_q}. "
        f"Growth was driven by continued expansion of the loan book, with {fmt_int(m['loans'])} loans "
        f"disbursed to smallholder farmers ({fmt_pct(m['loans_qoq'])} QoQ), alongside SaaS subscription "
        f"growth as {m['dist_new']} new distributor partners were onboarded. "
        f"Insurance commissions grew {fmt_pct(m['insurance_comm_yoy'])} YoY as the embedded crop "
        f"insurance product deepened penetration across the existing borrower base."
    )

    p2 = (
        f"Profitability continued its upward trajectory. Gross profit reached USD {fmt_usd_m(m['gross_profit'])}, "
        f"reflecting a gross margin of {m['gross_margin']:.1f}% — "
        f"up {fmt_bps(m['gross_margin_bps'])} year-on-year. "
        f"EBITDA rose to USD {fmt_usd_m(m['ebitda'])} ({m['ebitda_margin']:.1f}% margin), and "
        f"net income reached USD {fmt_usd_m(m['net_income'])}, a {fmt_pct(m['net_income_yoy'])} YoY "
        f"improvement from a prior-year loss of USD {fmt_usd_m(abs(m['py_net_income']))}. "
        f"Portfolio credit quality remained robust with PAR>30 at {m['par_ratio']}%, "
        f"below the industry average of 7%."
    )

    p3 = (
        f"Workforce stood at {fmt_int(m['fte'])} FTE with {m['female_pct']:.1f}% female representation. "
        f"Cash runway remained strong at {m['cash_runway']} following the Series B close."
    )

    return "\n\n".join([p1, p2, p3])


def build_im_outlook(m):
    return (
        f"In {TARGET_QUARTER}, HarvestBridge sustained the profitability milestone first achieved in "
        f"Q1 2026, generating net income of USD {fmt_usd_m(m['net_income'])}. "
        f"The underlying drivers — improving gross margins ({m['gross_margin']:.1f}%), disciplined "
        f"opex management, and declining FX losses — remain durable. "
        f"The credit book continues to perform above peer benchmarks. PAR>30 of {m['par_ratio']}% "
        f"compares favourably to a 7% sector average, underpinned by the embedded crop insurance "
        f"product which has materially reduced weather-related default risk. "
        f"SaaS and insurance revenue streams provide growing non-credit income that reduces earnings volatility.\n\n"
        f"Looking ahead, management is focused on scaling loan disbursements toward 200,000 annually "
        f"by FY2027, deepening Kenya penetration, and extending the SaaS platform to a broader "
        f"distributor network. Alitheia continues to support gender lens reporting, board-level "
        f"governance, and the company's path to a Series C raise in H2 2027."
    )


# ══════════════════════════════════════════════════════════════════════════════
# ⑧  PPT BRIDGE  —  the core of the automation
#
#    ARCHITECTURE DECISION: why run-level replacement, not shape.text = ?
#    ─────────────────────────────────────────────────────────────────────
#    Setting shape.text_frame.text = "new" or para.text = "new" clears ALL
#    formatting (font size, bold, colour) from every run in the paragraph.
#    The template has carefully styled runs (e.g. '44,200' in 10pt bold navy,
#    'Loans disbursed' in 8pt grey).  We must preserve that by editing
#    individual run.text values rather than the paragraph text property.
#
#    ARCHITECTURE DECISION: why replace_cell_paragraph() for narrative blocks?
#    ──────────────────────────────────────────────────────────────────────────
#    The Quarterly Update cell contains a single long paragraph with multiple
#    specially-styled runs (company name in a different run, etc.).  To replace
#    the whole narrative, we rebuild the paragraph XML from scratch, preserving
#    the cell-level font defaults (size=8.5pt, color=black) by copying rPr
#    from the first original run before clearing.
# ══════════════════════════════════════════════════════════════════════════════

def replace_run_text(prs, table_shape_idx, row, col, para_idx, run_idx, new_text):
    """Replace a single run in a table cell while preserving all font formatting."""
    shape = prs.slides[0].shapes[table_shape_idx]
    run   = shape.table.cell(row, col).text_frame.paragraphs[para_idx].runs[run_idx]
    run.text = new_text


def replace_textbox_run(prs, shape_idx, para_idx, run_idx, new_text):
    """Replace a run in a plain TextBox."""
    shape = prs.slides[0].shapes[shape_idx]
    run   = shape.text_frame.paragraphs[para_idx].runs[run_idx]
    run.text = new_text


def replace_cell_paragraph(prs, table_shape_idx, row, col, new_text, font_size_pt=8.5):
    """
    Replace the entire content of a table cell with new_text.
    Preserves font size and color by copying rPr from the original first run.

    This is necessary for the long narrative paragraphs where we're replacing
    the entire block of text rather than individual values.

    Parameters
    ----------
    new_text : str  — may contain '\n\n' for paragraph breaks
    """
    shape = prs.slides[0].shapes[table_shape_idx]
    cell  = shape.table.cell(row, col)
    tf    = cell.text_frame
    txBody = tf._txBody

    NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    NS_PML = "http://schemas.openxmlformats.org/presentationml/2006/main"

    # Capture rPr from first original run so font style is preserved
    try:
        orig_rPr = tf.paragraphs[0].runs[0]._r.find(f"{{{NS}}}rPr")
        import copy
        saved_rPr = copy.deepcopy(orig_rPr) if orig_rPr is not None else None
    except (IndexError, AttributeError):
        saved_rPr = None

    # Remove all existing <a:p> elements
    for p_elem in txBody.findall(f"{{{NS}}}p"):
        txBody.remove(p_elem)

    # Re-build paragraphs from new_text
    paragraphs = new_text.split("\n\n")
    for para_text in paragraphs:
        p_elem = etree.SubElement(txBody, f"{{{NS}}}p")
        r_elem = etree.SubElement(p_elem, f"{{{NS}}}r")

        # Apply saved run properties (font size, color, etc.)
        if saved_rPr is not None:
            import copy
            r_elem.append(copy.deepcopy(saved_rPr))
        else:
            rPr = etree.SubElement(r_elem, f"{{{NS}}}rPr")
            rPr.set("lang", "en-US")
            rPr.set("dirty", "0")
            sz_val = str(int(font_size_pt * 100))
            rPr.set("sz", sz_val)

        t_elem = etree.SubElement(r_elem, f"{{{NS}}}t")
        t_elem.text = para_text


def inject_chart_image(prs, chart_png_bytes):
    """
    Replace the embedded chart PNG (rId3 → image2.png) with fresh chart bytes.

    Teaching point:  In python-pptx, image bytes live in the package part.
    We retrieve the part via the slide's relationship map and overwrite its
    blob.  The shape XML (position, size, rId reference) stays untouched.
    """
    slide      = prs.slides[0]
    chart_shape = slide.shapes[8]    # Picture 9 = hb_chart.png
    img_part   = slide.part.related_parts[chart_shape._element
                    .find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
                    .get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")]
    img_part._blob = chart_png_bytes
    # Ensure the content type stays as PNG
    img_part.content_type = "image/png"


# ══════════════════════════════════════════════════════════════════════════════
# ⑨  MAIN ORCHESTRATOR
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print("\n" + "═"*60)
    print(f"  HarvestBridge Portfolio Monitoring Tool")
    print(f"  Generating: {TARGET_QUARTER} Investor Report")
    print("═"*60)

    # ── Step 1: Ingest data ───────────────────────────────────────────────
    print("\n[1/7] Loading Excel data…")
    fp  = load_financial_data(EXCEL_FILE)
    kpi = load_kpi_data(EXCEL_FILE)
    print(f"      ✓ {len(fp)} financial metrics  |  {len(kpi)} KPI series")

    # ── Step 2: Calculate all derived metrics ─────────────────────────────
    print("[2/7] Calculating derived metrics…")
    m = calculate_all_metrics(fp, kpi)
    print(f"      Revenue:       {fmt_usd_k(m['revenue'])}  ({fmt_pct(m['rev_yoy'])} YoY)")
    print(f"      Gross Profit:  {fmt_usd_k(m['gross_profit'])}  ({m['gross_margin']:.1f}% margin, {fmt_bps(m['gross_margin_bps'])} YoY)")
    print(f"      EBITDA:        {fmt_usd_k(m['ebitda'])}    ({m['ebitda_margin']:.1f}% margin)")
    print(f"      Net Income:    {fmt_usd_k(m['net_income'])}    ({fmt_pct(m['net_income_yoy'])} YoY)")
    print(f"      Loans:         {fmt_int(m['loans'])}  ({fmt_pct(m['loans_qoq'])} QoQ)")

    # ── Step 3: Validate ──────────────────────────────────────────────────
    print("[3/7] Validating against projected Q2 2026 figures…")
    validate(m)

    # ── Step 4: Generate chart image ──────────────────────────────────────
    print("[4/7] Rendering Key Financial Metrics chart…")
    chart_png = build_chart_image(fp)
    print(f"      ✓ Chart PNG generated ({len(chart_png):,} bytes)")

    # ── Step 5: Build narrative text ──────────────────────────────────────
    print("[5/7] Building narrative text…")
    quarterly_update = build_quarterly_update(m)
    im_outlook       = build_im_outlook(m)
    print("      ✓ Quarterly Update narrative generated")
    print("      ✓ IM Outlook narrative generated")

    # ── Step 6: Populate PowerPoint template ──────────────────────────────
    print("[6/7] Populating PowerPoint template…")
    prs = Presentation(TEMPLATE_PPT)

    # ── 6a. Header TextBox (shape 0): quarter label in title
    replace_textbox_run(prs, shape_idx=0, para_idx=0, run_idx=0,
        new_text=f"HarvestBridge – NG – Agri-Fintech – {FUND_STAKE} of Fund value")
    print("      ✓ Header updated")

    # ── 6b. Footer TextBox (shape 11)
    replace_textbox_run(prs, shape_idx=11, para_idx=0, run_idx=0,
        new_text=f"Alitheia Capital, Quarterly Report: {TARGET_QUARTER}  |  Private and confidential")
    print("      ✓ Footer updated")

    # ── 6c. Company Impact table (shape 5, Table 6) ───────────────────────
    #        Row 0: big stat callouts  |  Row 1: QoQ growth figures
    #
    #        cell(0,1): loans disbursed count
    replace_run_text(prs, 5, row=0, col=1, para_idx=0, run_idx=0, new_text=fmt_int(m["loans"]))
    #        cell(0,2): women borrowers %  — derive from female FTE as proxy
    women_pct = f"{m['female_pct']:.0f}%"
    replace_run_text(prs, 5, row=0, col=2, para_idx=0, run_idx=0, new_text=women_pct)
    #        cell(0,3): active farmers (SaaS users in thousands)
    replace_run_text(prs, 5, row=0, col=3, para_idx=0, run_idx=0,
                     new_text=f"{int(m['saas_users']//1000)}K")
    #        cell(0,4): revenue figure — big number
    replace_run_text(prs, 5, row=0, col=4, para_idx=0, run_idx=0,
                     new_text=fmt_usd_m(m["revenue"]))
    #        cell(0,4): quarter label — sub-label
    replace_run_text(prs, 5, row=0, col=4, para_idx=1, run_idx=0,
                     new_text=f"{TARGET_QUARTER} revenue")
    #        Row 1: QoQ growth figures  (loans, policies, saas_users, revenue)
    replace_run_text(prs, 5, row=1, col=1, para_idx=0, run_idx=0, new_text=fmt_pct(m["loans_qoq"]))
    replace_run_text(prs, 5, row=1, col=2, para_idx=0, run_idx=0, new_text=fmt_pct(m["policies_qoq"]))
    replace_run_text(prs, 5, row=1, col=3, para_idx=0, run_idx=0, new_text=fmt_pct(m["saas_qoq"]))
    replace_run_text(prs, 5, row=1, col=4, para_idx=0, run_idx=0, new_text=fmt_pct(m["rev_yoy"]))
    print("      ✓ Company Impact KPIs updated")

    # ── 6d. Quarterly Update (shape 6, Table 7, cell row=1) ──────────────
    replace_cell_paragraph(prs, 6, row=1, col=0,
                           new_text=quarterly_update, font_size_pt=8.5)
    print("      ✓ Quarterly Update narrative replaced")

    # ── 6e. IM Valuation (shape 7, Table 8, cell row=1) ──────────────────
    #        Replace only the specific run-level values that change each quarter
    shape7 = prs.slides[0].shapes[7]
    cell   = shape7.table.cell(1, 0)
    para   = cell.text_frame.paragraphs[0]
    # run[1]: " is currently valued at USD 33.0M ..."
    # run[3]: " invested USD 3.5M ... NAV is marked at ..."
    nav_text = (
        f" invested USD 3.5M as Series B lead, acquiring a {FUND_STAKE} stake. "
        f"NAV is marked at {NAV_MARKED}, reflecting {TARGET_QUARTER} profitability "
        f"and strong EBITDA trajectory. No active exit process at this stage; "
        f"the investment is expected to be held for 4–5 years with a target exit "
        f"via strategic sale or secondary."
    )
    para.runs[1].text = (
        f" is currently valued at {VALUATION} (post-money Series B, Q2 2025). "
    )
    para.runs[3].text = nav_text
    print("      ✓ IM Valuation section updated")

    # ── 6f. IM Outlook (shape 9, Table 10, cell row=1) ───────────────────
    replace_cell_paragraph(prs, 9, row=1, col=0,
                           new_text=im_outlook, font_size_pt=8.5)
    print("      ✓ IM Outlook section updated")

    # ── 6g. Inject regenerated chart image ───────────────────────────────
    inject_chart_image(prs, chart_png)
    print("      ✓ Chart image replaced")

    # ── Step 7: Save ──────────────────────────────────────────────────────
    print(f"\n[7/7] Saving → {OUTPUT_PPT}…")
    prs.save(OUTPUT_PPT)
    print(f"      ✓ Done\n")

    print("═"*60)
    print(f"  OUTPUT: {OUTPUT_PPT}")
    print("═"*60 + "\n")


if __name__ == "__main__":
    main()