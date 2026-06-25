"""
config.py — Central configuration for HarvestBridge Portfolio Monitoring Tool.

All runtime constants, sheet mappings, shape maps, and KPI definitions live here.
To support a new quarter, add data to Excel — no code changes required.
"""

from pathlib import Path

# ─────────────────────────────────────────────────────────────────────────────
# PATHS
# ─────────────────────────────────────────────────────────────────────────────
BASE_DIR      = Path(__file__).parent
TEMPLATE_PATH = BASE_DIR / "templates" / "HarvestBridge_Template.pptx"
OUTPUT_DIR    = BASE_DIR / "outputs" / "reports"
LOG_DIR       = BASE_DIR / "logs"
ASSETS_DIR    = BASE_DIR / "assets"

# ─────────────────────────────────────────────────────────────────────────────
# COMPANY METADATA  (update when company details change)
# ─────────────────────────────────────────────────────────────────────────────
COMPANY = {
    "name":          "HarvestBridge Limited",
    "sector":        "Agri-fintech",
    "countries":     "Nigeria and Kenya",
    "hq":            "Lagos",
    "fund_stake_pct": 10.6,
    "fund_label":    "NG – Agri-Fintech",
    "series":        "Series B",
    "invested_usd_m": 3.5,
    "nav_usd_m":     4.2,
    "valuation_usd_m": 33.0,
    "cost_multiple": 1.2,
    "investment_quarter": "Q2 2025",
    "exit_horizon_years": "4–5",
    "exit_target": "strategic sale or secondary",
    "next_raise": "Series C raise in H2 2027",
    "par30_ratio_pct": 4.8,          # Portfolio-at-risk >30 days (%)
    "par30_sector_avg_pct": 7.0,     # Sector average PAR>30
    "loan_target_annual": 200_000,   # Management target loans/year by FY2027
    "alitheia_firm": "Alitheia Capital",
    "report_title": "Quarterly Report",
}

# ─────────────────────────────────────────────────────────────────────────────
# EXCEL SHEET NAMES
# ─────────────────────────────────────────────────────────────────────────────
SHEET_FINANCIAL = "Financial Performance"
SHEET_KPI       = "KPI Dashboard"

# ─────────────────────────────────────────────────────────────────────────────
# REQUIRED FINANCIAL METRICS  (must be present in Financial Performance sheet)
# ─────────────────────────────────────────────────────────────────────────────
REQUIRED_FINANCIAL_METRICS = [
    "Total revenue",
    "Gross profit",
    "Total operating expenses",
    "EBITDA",
    "EBIT",
    "Net income / (loss)",
    "Gross margin (%)",
    "EBITDA margin (%)",
]

# ─────────────────────────────────────────────────────────────────────────────
# REQUIRED KPI METRICS  (must be present in KPI Dashboard sheet)
# ─────────────────────────────────────────────────────────────────────────────
REQUIRED_KPI_METRICS = [
    "No. of loans disbursed to smallholder farmers",
    "Active SaaS platform users (farmers & agents)",
    "FTE headcount",
]

# ─────────────────────────────────────────────────────────────────────────────
# KPI DISPLAY CONFIG  — drives the 4-column KPI impact table in the PPT
#
# source options:
#   "kpi"         → look up metric_name in the KPI Dashboard sheet (col_idx=1)
#   "financial"   → look up metric_name in Financial Performance sheet
#   "kpi_ratio"   → compute numerator_metric / denominator_metric from KPI sheet
#
# format options:
#   "integer_comma"  → 44,200
#   "integer_k"      → 68.4K
#   "usd_m"          → $3.8M
#   "percent"        → 51%
#
# growth_type:
#   "qoq"  → vs prior quarter
#   "yoy"  → vs same quarter prior year
# ─────────────────────────────────────────────────────────────────────────────
KPI_DISPLAY_CONFIG = [
    {
        "key":          "kpi_1",
        "label":        "Loans disbursed",
        "source":       "kpi",
        "metric":       "No. of loans disbursed to smallholder farmers",
        "format":       "integer_comma",
        "growth_type":  "qoq",
    },
    {
        "key":          "kpi_2",
        "label":        "Female workforce",
        "source":       "kpi_ratio",
        "numerator":    "Female FTE headcount",
        "denominator":  "FTE headcount",
        "format":       "percent",
        "growth_type":  "qoq",
    },
    {
        "key":          "kpi_3",
        "label":        "SaaS users",
        "source":       "kpi",
        "metric":       "Active SaaS platform users (farmers & agents)",
        "format":       "integer_k",
        "growth_type":  "qoq",
    },
    {
        "key":          "kpi_4",
        "label":        "{quarter} revenue",   # {quarter} replaced at runtime
        "source":       "financial",
        "metric":       "Total revenue",
        "format":       "usd_m",
        "growth_type":  "yoy",
    },
]

# ─────────────────────────────────────────────────────────────────────────────
# POWERPOINT SHAPE MAP
#
# Identifies each logical section → shape name in the PPTX.
# Shape names come from the actual template file (View → Selection Pane).
# We fall back to shape_index if name-based lookup fails.
# ─────────────────────────────────────────────────────────────────────────────
SHAPE_MAP = {
    "company_header":         {"name": "TextBox 1",   "index": 0},
    "rating_table":           {"name": "Table 2",     "index": 1},
    "description_table":      {"name": "Table 4",     "index": 3},
    "kpi_table":              {"name": "Table 6",     "index": 5},
    "quarterly_update_table": {"name": "Table 7",     "index": 6},
    "valuation_table":        {"name": "Table 8",     "index": 7},
    "chart_picture":          {"name": "Picture 9",   "index": 8},
    "outlook_table":          {"name": "Table 10",    "index": 9},
    "footer":                 {"name": "TextBox 12",  "index": 11},
}

# ─────────────────────────────────────────────────────────────────────────────
# PLACEHOLDER TOKENS
# These tokens are embedded in the template PPTX by scripts/create_template.py.
# The ppt_generator finds them and replaces with computed values.
# ─────────────────────────────────────────────────────────────────────────────
PLACEHOLDER = {
    "COMPANY_HEADER":    "{{COMPANY_HEADER}}",
    "KPI_1":             "{{KPI_1}}",
    "KPI_2":             "{{KPI_2}}",
    "KPI_3":             "{{KPI_3}}",
    "KPI_4":             "{{KPI_4}}",
    "KPI_1_QOQ":         "{{KPI_1_QOQ}}",
    "KPI_2_QOQ":         "{{KPI_2_QOQ}}",
    "KPI_3_QOQ":         "{{KPI_3_QOQ}}",
    "KPI_4_QOQ":         "{{KPI_4_QOQ}}",
    "KPI_1_SINCE_INV":   "{{KPI_1_SINCE_INV}}",
    "KPI_2_SINCE_INV":   "{{KPI_2_SINCE_INV}}",
    "KPI_3_SINCE_INV":   "{{KPI_3_SINCE_INV}}",
    "KPI_4_SINCE_INV":   "{{KPI_4_SINCE_INV}}",
    "QUARTERLY_UPDATE":  "{{QUARTERLY_UPDATE}}",
    "VALUATION_UPDATE":  "{{VALUATION_UPDATE}}",
    "OUTLOOK":           "{{OUTLOOK}}",
    "FOOTER":            "{{FOOTER}}",
}

# ─────────────────────────────────────────────────────────────────────────────
# CHART STYLING  (matches PPTX template palette)
# ─────────────────────────────────────────────────────────────────────────────
CHART_COLORS = {
    "revenue":      "#004672",   # Navy blue
    "ebitda":       "#BB9438",   # Gold
    "gross_margin": "#2C7BB6",   # Steel blue (right-axis line)
    "ebitda_margin":"#1A9641",   # Green (right-axis line)
    "net_income":   "#D7191C",   # Red for losses / darkgreen for profit
    "background":   "#FFFFFF",
    "grid":         "#E8E8E8",
    "text":         "#404040",
}

# ─────────────────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────────────────
LOG_LEVEL        = "INFO"
LOG_MAX_BYTES    = 10 * 1024 * 1024   # 10 MB
LOG_BACKUP_COUNT = 5