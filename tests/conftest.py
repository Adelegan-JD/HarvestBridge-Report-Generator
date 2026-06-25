"""
tests/conftest.py — Shared pytest fixtures.
"""

import io
import pytest
import pandas as pd
from pathlib import Path
from unittest.mock import MagicMock

from src.data_loader import QuarterColumns
from src.calculator import FinancialMetrics, KPIMetrics, ReportData


# ── Quarter columns fixture ───────────────────────────────────────────────────
@pytest.fixture
def sample_quarter_cols():
    quarters = ["Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Q1 2026"]
    return QuarterColumns(
        all_quarters=quarters,
        actual_quarters=quarters,
        projected_quarters=[],
        latest_actual="Q1 2026",
        prior_quarter="Q4 2025",
        yoy_quarter="Q1 2025",
        col_map={q: q for q in quarters},
        is_projected={q: False for q in quarters},
    )


# ── Financial DataFrame fixture ───────────────────────────────────────────────
@pytest.fixture
def sample_df_financial():
    quarters = ["Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Q1 2026"]
    data = {
        "Q1 2025": [2800, 1540, 680, 420, 160, 1425, 1375, 750, 310, 205, 110, 225, 120, 105, 80, 25, 30, -198, 0.509, 0.080],
        "Q2 2025": [3060, 1680, 740, 460, 180, 1440, 1620, 815, 380, 240, 145, 425, 130, 115, 45, 35, 30, 215, 0.529, 0.139],
        "Q3 2025": [3305, 1845, 800, 475, 185, 1485, 1820, 855, 420, 250, 155, 615, 140, 120, 48, 40, 32, 395, 0.549, 0.186],
        "Q4 2025": [3675, 2050, 890, 530, 205, 1570, 2105, 902, 480, 265, 158, 899, 150, 122, 50, 42, 35, 672, 0.573, 0.245],
        "Q1 2026": [3820, 2125, 930, 570, 195, 1630, 2190, 935, 495, 275, 162, 935, 155, 125, 52, 44, 37, 417, 0.573, 0.245],
    }
    metrics = [
        "Total revenue", "Loan facilitation fees", "SaaS subscription revenue",
        "Insurance commissions", "Other income", "Total cost of sales",
        "Gross profit", "Total operating expenses", "Sales & marketing",
        "General & administrative", "Research & development",
        "EBITDA", "Depreciation & amortisation", "EBIT",
        "Interest expense", "FX loss (NGN/KES)", "Income tax expense",
        "Net income / (loss)", "Gross margin (%)", "EBITDA margin (%)",
    ]
    return pd.DataFrame(data, index=metrics)


# ── KPI DataFrame fixture ─────────────────────────────────────────────────────
@pytest.fixture
def sample_df_kpi():
    data = {
        "Category":   ["Operations", "People", "People", "Lending", "Crop Insurance", "Farm SaaS", "Farm SaaS"],
        "KPI Metric": [
            "Cash runway (months)",
            "FTE headcount",
            "Female FTE headcount",
            "No. of loans disbursed to smallholder farmers",
            "Number of active insurance policies",
            "Active SaaS platform users (farmers & agents)",
            "Monthly active distributor partners",
        ],
        "Q4 2025": [18, 187, 96, 38400, 29100, 61500, 47],
        "Q1 2026": [22, 201, 103, 44200, 33800, 68400, 54],
    }
    return pd.DataFrame(data)


# ── FinancialMetrics fixture ──────────────────────────────────────────────────
@pytest.fixture
def sample_financial_metrics():
    return FinancialMetrics(
        quarter="Q1 2026",
        total_revenue=3820, gross_profit=2190, ebitda=935,
        ebit=785, net_income=417,
        gross_margin=0.573, ebitda_margin=0.245,
        revenue_yoy=0.364, revenue_qoq=0.039,
        ebitda_yoy=3.156, ebitda_qoq=0.040,
        gross_margin_delta_bps_yoy=640,
    )


# ── KPIMetrics fixture ────────────────────────────────────────────────────────
@pytest.fixture
def sample_kpi_metrics():
    return KPIMetrics(
        quarter="Q1 2026",
        cash_runway_months=22,
        fte_total=201, fte_female=103, female_pct=0.512,
        loans_disbursed=44200, insurance_policies=33800,
        saas_users=68400, distributor_partners=54,
        loans_qoq=0.151, saas_qoq=0.112, insurance_qoq=0.162,
        partners_qoq=0.149, distributor_new=7,
    )


# ── Full ReportData fixture ───────────────────────────────────────────────────
@pytest.fixture
def sample_report_data(sample_quarter_cols, sample_financial_metrics, sample_kpi_metrics):
    yoy = FinancialMetrics(
        quarter="Q1 2025",
        total_revenue=2800, gross_profit=1375, ebitda=225,
        net_income=-198, gross_margin=0.509, ebitda_margin=0.080,
        insurance_commissions=420,
    )
    prior = FinancialMetrics(
        quarter="Q4 2025",
        total_revenue=3675, gross_profit=2105, ebitda=899,
        net_income=672, gross_margin=0.573, ebitda_margin=0.245,
    )
    all_fin = {
        "Q1 2025": yoy,
        "Q4 2025": prior,
        "Q1 2026": sample_financial_metrics,
    }
    return ReportData(
        report_quarter="Q1 2026",
        is_projected=False,
        quarter_cols=sample_quarter_cols,
        current=sample_financial_metrics,
        current_kpi=sample_kpi_metrics,
        prior=prior,
        yoy=yoy,
        all_financials=all_fin,
        all_kpi={"Q1 2026": sample_kpi_metrics},
    )