"""
src/calculator.py - Metric calculation engine.

This module turns the raw Excel workbook data into clean report data.
In plain terms: it reads the numbers, calculates growth, and packages the
results for the narrative, charts, and PowerPoint generator.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Dict, Optional

import pandas as pd

from src.data_loader import (
    RawData,
    QuarterColumns,
    get_fin_value,
    get_kpi_value,
)
from src.logging_config import get_logger
from src.utils import bps_change, pct_change, safe_divide

log = get_logger("calculator")


@dataclass
class FinancialMetrics:
    """Financial numbers for one quarter. Values are in USD thousands."""

    quarter: str

    # Revenue lines.
    loan_fees: float = 0.0
    saas_revenue: float = 0.0
    insurance_commissions: float = 0.0
    other_income: float = 0.0
    total_revenue: float = 0.0

    # Cost of sales and gross profit.
    tech_infra: float = 0.0
    credit_loss_provision: float = 0.0
    third_party_data: float = 0.0
    total_cogs: float = 0.0
    gross_profit: float = 0.0

    # Operating expenses.
    sales_marketing: float = 0.0
    g_and_a: float = 0.0
    r_and_d: float = 0.0
    total_opex: float = 0.0

    # Profitability.
    ebitda: float = 0.0
    depreciation: float = 0.0
    ebit: float = 0.0

    # Below-the-line items.
    interest_expense: float = 0.0
    fx_loss: float = 0.0
    income_tax: float = 0.0
    net_income: float = 0.0

    # Margins are stored as fractions: 0.573 means 57.3%.
    gross_margin: float = 0.0
    ebitda_margin: float = 0.0

    # Quarter-on-quarter growth, comparing to the immediately previous quarter.
    revenue_qoq: Optional[float] = None
    gross_profit_qoq: Optional[float] = None
    ebitda_qoq: Optional[float] = None
    net_income_qoq: Optional[float] = None
    gross_margin_delta_bps_qoq: Optional[float] = None

    # Year-on-year growth, comparing to the same quarter in the prior year.
    revenue_yoy: Optional[float] = None
    gross_profit_yoy: Optional[float] = None
    ebitda_yoy: Optional[float] = None
    net_income_yoy: Optional[float] = None
    gross_margin_delta_bps_yoy: Optional[float] = None
    ebitda_margin_delta_bps_yoy: Optional[float] = None

    # Growth since the investment quarter configured for the company.
    revenue_since_inv: Optional[float] = None
    ebitda_since_inv: Optional[float] = None


@dataclass
class KPIMetrics:
    """Operational KPI numbers for one quarter."""

    quarter: str

    # Current quarter values.
    cash_runway_months: Optional[float] = None
    fte_total: Optional[float] = None
    fte_female: Optional[float] = None
    female_pct: Optional[float] = None
    female_board_pct: Optional[float] = None
    female_exec_pct: Optional[float] = None
    female_midmgmt_pct: Optional[float] = None
    loans_disbursed: Optional[float] = None
    insurance_policies: Optional[float] = None
    claims_paid: Optional[float] = None
    saas_users: Optional[float] = None
    distributor_partners: Optional[float] = None

    # Growth or movement from comparison quarters.
    loans_qoq: Optional[float] = None
    insurance_qoq: Optional[float] = None
    saas_qoq: Optional[float] = None
    partners_qoq: Optional[float] = None
    fte_qoq: Optional[float] = None
    female_pct_delta_ppt: Optional[float] = None
    distributor_new: Optional[float] = None
    loans_since_inv: Optional[float] = None
    saas_since_inv: Optional[float] = None


@dataclass
class ReportData:
    """
    One complete package of report-ready data.

    Downstream modules use this instead of reading Excel directly.
    """

    report_quarter: str
    is_projected: bool
    quarter_cols: QuarterColumns
    current: FinancialMetrics
    current_kpi: KPIMetrics
    prior: Optional[FinancialMetrics] = None
    yoy: Optional[FinancialMetrics] = None
    all_financials: Dict[str, FinancialMetrics] = field(default_factory=dict)
    all_kpi: Dict[str, KPIMetrics] = field(default_factory=dict)


class MetricCalculator:
    """
    Converts raw workbook data into fully calculated report data.

    This is the main calculation class used by the Streamlit app.
    """

    def __init__(
        self,
        kpi_display_config: list,
        investment_quarter: Optional[str] = None,
    ):
        self.kpi_cfg = kpi_display_config
        self.investment_q = investment_quarter

    def compute(self, raw: RawData, target_quarter: str = None) -> ReportData:
        """
        Build the full report data package for one quarter.

        The app can pass a selected quarter. If it does not, we report on the
        latest completed quarter detected in the workbook.
        """
        qc = raw.quarter_cols
        all_actual = qc.actual_quarters
        latest, prior_q, yoy_q = self._resolve_report_quarter(
            qc,
            all_actual,
            target_quarter,
        )

        # Convert each financial quarter into a clean Python object.
        all_fin: Dict[str, FinancialMetrics] = {}
        for quarter in all_actual:
            all_fin[quarter] = self._extract_financial(raw.df_financial, quarter)

        # Use the investment quarter as a baseline when it is available.
        inv_fin: Optional[FinancialMetrics] = None
        if self.investment_q and self.investment_q in qc.all_quarters:
            inv_fin = self._extract_financial(raw.df_financial, self.investment_q)

        current = all_fin[latest]
        prior_fm = all_fin.get(prior_q) if prior_q else None
        yoy_fm = all_fin.get(yoy_q) if yoy_q else None
        self._fill_financial_growth(current, prior_fm, yoy_fm, inv_fin)

        # KPI data may not have every quarter, so only read what is present.
        all_kpi: Dict[str, KPIMetrics] = {}
        for quarter in raw.kpi_quarters:
            all_kpi[quarter] = self._extract_kpi(raw.df_kpi, quarter)

        curr_kpi = all_kpi.get(latest, KPIMetrics(quarter=latest))
        prior_kpi = self._find_prior_kpi(all_kpi, raw.kpi_quarters, prior_q, latest)
        inv_kpi = all_kpi.get(self.investment_q) if self.investment_q else None
        self._fill_kpi_growth(curr_kpi, prior_kpi, inv_kpi)

        log.info(
            "Computed metrics for %s: Revenue=%.0f, EBITDA=%.0f, Net Income=%.0f",
            latest,
            current.total_revenue,
            current.ebitda,
            current.net_income,
        )

        return ReportData(
            report_quarter=latest,
            is_projected=qc.is_projected.get(latest, False),
            quarter_cols=qc,
            current=current,
            current_kpi=curr_kpi,
            prior=prior_fm,
            yoy=yoy_fm,
            all_financials=all_fin,
            all_kpi=all_kpi,
        )

    def _resolve_report_quarter(
        self,
        qc: QuarterColumns,
        all_actual: list,
        target_quarter: Optional[str],
    ) -> tuple:
        """Decide which quarter is current, prior, and year-on-year."""
        if target_quarter and target_quarter in all_actual:
            latest = target_quarter
            idx = all_actual.index(target_quarter)
            prior_q = all_actual[idx - 1] if idx > 0 else None

            # Example: Q1 2026 should compare year-on-year to Q1 2025.
            match = re.search(r"Q(\d)\s+(\d{4})", latest)
            if match:
                yoy_candidate = f"Q{match.group(1)} {int(match.group(2)) - 1}"
                yoy_q = yoy_candidate if yoy_candidate in all_actual else None
            else:
                yoy_q = None
            return latest, prior_q, yoy_q

        return qc.latest_actual, qc.prior_quarter, qc.yoy_quarter

    def _extract_financial(
        self,
        df: pd.DataFrame,
        quarter: str,
    ) -> FinancialMetrics:
        """
        Read one quarter's financial rows from the workbook.

        The workbook has labelled rows such as "Total revenue" and "EBITDA".
        This method picks the rows the report needs and gives them clear names.
        """
        g = lambda metric: get_fin_value(df, metric, quarter) or 0.0

        total_rev = g("Total revenue")
        gross_prof = g("Gross profit")
        ebitda = g("EBITDA")

        # Excel users may type 57.3 or 0.573 for 57.3%.
        # The report expects 0.573, so convert values above 1 into fractions.
        gm_stored = get_fin_value(df, "Gross margin (%)", quarter)
        ebitda_stored = get_fin_value(df, "EBITDA margin (%)", quarter)
        if gm_stored is not None and gm_stored > 1.0:
            gm_stored = gm_stored / 100
        if ebitda_stored is not None and ebitda_stored > 1.0:
            ebitda_stored = ebitda_stored / 100

        gross_margin = (
            gm_stored
            if gm_stored is not None
            else safe_divide(gross_prof, total_rev)
        )
        ebitda_margin = (
            ebitda_stored
            if ebitda_stored is not None
            else safe_divide(ebitda, total_rev)
        )

        return FinancialMetrics(
            quarter=quarter,
            loan_fees=g("Loan facilitation fees"),
            saas_revenue=g("SaaS subscription revenue"),
            insurance_commissions=g("Insurance commissions"),
            other_income=g("Other income"),
            total_revenue=total_rev,
            tech_infra=g("Technology & infrastructure"),
            credit_loss_provision=g("Credit loss provision"),
            third_party_data=g("Third-party data & APIs"),
            total_cogs=g("Total cost of sales"),
            gross_profit=gross_prof,
            sales_marketing=g("Sales & marketing"),
            g_and_a=g("General & administrative"),
            r_and_d=g("Research & development"),
            total_opex=g("Total operating expenses"),
            ebitda=ebitda,
            depreciation=g("Depreciation & amortisation"),
            ebit=g("EBIT"),
            interest_expense=g("Interest expense"),
            fx_loss=g("FX loss (NGN/KES)"),
            income_tax=g("Income tax expense"),
            net_income=g("Net income / (loss)"),
            gross_margin=gross_margin,
            ebitda_margin=ebitda_margin,
        )

    def _fill_financial_growth(
        self,
        current: FinancialMetrics,
        prior: Optional[FinancialMetrics],
        yoy: Optional[FinancialMetrics],
        inv: Optional[FinancialMetrics],
    ) -> None:
        """Add comparison growth numbers to the current financial quarter."""
        if prior:
            current.revenue_qoq = pct_change(
                current.total_revenue,
                prior.total_revenue,
            )
            current.gross_profit_qoq = pct_change(
                current.gross_profit,
                prior.gross_profit,
            )
            current.ebitda_qoq = pct_change(current.ebitda, prior.ebitda)
            current.net_income_qoq = pct_change(
                current.net_income,
                prior.net_income,
            )
            current.gross_margin_delta_bps_qoq = bps_change(
                current.gross_margin,
                prior.gross_margin,
            )

        if yoy:
            current.revenue_yoy = pct_change(
                current.total_revenue,
                yoy.total_revenue,
            )
            current.gross_profit_yoy = pct_change(
                current.gross_profit,
                yoy.gross_profit,
            )
            current.ebitda_yoy = pct_change(current.ebitda, yoy.ebitda)
            current.net_income_yoy = pct_change(current.net_income, yoy.net_income)
            current.gross_margin_delta_bps_yoy = bps_change(
                current.gross_margin,
                yoy.gross_margin,
            )
            current.ebitda_margin_delta_bps_yoy = bps_change(
                current.ebitda_margin,
                yoy.ebitda_margin,
            )

        if inv:
            current.revenue_since_inv = pct_change(
                current.total_revenue,
                inv.total_revenue,
            )
            current.ebitda_since_inv = pct_change(current.ebitda, inv.ebitda)

    def _extract_kpi(self, df: pd.DataFrame, quarter: str) -> KPIMetrics:
        """
        Read one quarter's operational KPI rows from the workbook.

        KPIs are non-financial measures such as headcount, users, loans, and
        insurance policies.
        """
        g = lambda metric: get_kpi_value(df, metric, quarter, metric_col_idx=1)

        fte_total = g("FTE headcount")
        fte_female = g("Female FTE headcount")
        female_pct = safe_divide(fte_female, fte_total) if fte_total else None

        return KPIMetrics(
            quarter=quarter,
            cash_runway_months=g("Cash runway (months)"),
            fte_total=fte_total,
            fte_female=fte_female,
            female_pct=female_pct,
            female_board_pct=g("Female representation on the Board (%)"),
            female_exec_pct=g("Female executives (%)"),
            female_midmgmt_pct=g("Female mid-management (%)"),
            loans_disbursed=g("No. of loans disbursed to smallholder farmers"),
            insurance_policies=g("Number of active insurance policies"),
            claims_paid=g("Claims paid out (USD '000)"),
            saas_users=g("Active SaaS platform users (farmers & agents)"),
            distributor_partners=g("Monthly active distributor partners"),
        )

    def _find_prior_kpi(
        self,
        all_kpi: Dict[str, KPIMetrics],
        kpi_quarters: list,
        prior_q: Optional[str],
        latest: str,
    ) -> Optional[KPIMetrics]:
        """Find the best available KPI quarter to compare against."""
        if prior_q and prior_q in all_kpi:
            return all_kpi[prior_q]

        candidates = [quarter for quarter in kpi_quarters if quarter != latest]
        if candidates:
            return all_kpi.get(candidates[-1])
        return None

    def _fill_kpi_growth(
        self,
        current: KPIMetrics,
        prior: Optional[KPIMetrics],
        inv: Optional[KPIMetrics],
    ) -> None:
        """Add comparison growth numbers to the current KPI quarter."""
        if prior:
            current.loans_qoq = pct_change(
                current.loans_disbursed,
                prior.loans_disbursed,
            )
            current.insurance_qoq = pct_change(
                current.insurance_policies,
                prior.insurance_policies,
            )
            current.saas_qoq = pct_change(current.saas_users, prior.saas_users)
            current.partners_qoq = pct_change(
                current.distributor_partners,
                prior.distributor_partners,
            )
            current.fte_qoq = pct_change(current.fte_total, prior.fte_total)

            if current.female_pct is not None and prior.female_pct is not None:
                current.female_pct_delta_ppt = (
                    current.female_pct - prior.female_pct
                ) * 100

            if (
                current.distributor_partners is not None
                and prior.distributor_partners is not None
            ):
                current.distributor_new = (
                    current.distributor_partners - prior.distributor_partners
                )

        if inv:
            current.loans_since_inv = pct_change(
                current.loans_disbursed,
                inv.loans_disbursed,
            )
            current.saas_since_inv = pct_change(current.saas_users, inv.saas_users)


def resolve_kpi_value(
    cfg_entry: dict,
    report_data: ReportData,
) -> tuple:
    """
    Resolve one KPI card configuration into a value and growth number.

    The PowerPoint generator uses this to decide what each KPI card should show.
    """
    source = cfg_entry["source"]
    growth_type = cfg_entry.get("growth_type", "qoq")
    curr = report_data.current
    curr_kpi = report_data.current_kpi

    value: Optional[float] = None

    if source == "financial":
        attr_map = {
            "Total revenue": "total_revenue",
            "Gross profit": "gross_profit",
            "EBITDA": "ebitda",
            "Net income / (loss)": "net_income",
        }
        attr = attr_map.get(cfg_entry["metric"])
        value = getattr(curr, attr) if attr else None

    elif source == "kpi":
        attr = _kpi_metric_to_attr(cfg_entry["metric"])
        value = getattr(curr_kpi, attr, None) if attr else None

    elif source == "kpi_ratio":
        num_attr = _kpi_metric_to_attr(cfg_entry.get("numerator", ""))
        den_attr = _kpi_metric_to_attr(cfg_entry.get("denominator", ""))
        num = getattr(curr_kpi, num_attr, None) if num_attr else None
        den = getattr(curr_kpi, den_attr, None) if den_attr else None
        value = safe_divide(num, den) if (num is not None and den) else None

    growth: Optional[float] = None

    if growth_type == "yoy":
        if source == "financial" and cfg_entry.get("metric") == "Total revenue":
            growth = curr.revenue_yoy

    elif growth_type == "qoq":
        kpi_growth_map = {
            "loans_disbursed": "loans_qoq",
            "saas_users": "saas_qoq",
            "insurance_policies": "insurance_qoq",
            "distributor_partners": "partners_qoq",
            "fte_total": "fte_qoq",
        }

        if source == "financial" and cfg_entry.get("metric") == "Total revenue":
            growth = curr.revenue_qoq
        elif source == "kpi":
            attr = _kpi_metric_to_attr(cfg_entry.get("metric", ""))
            growth_attr = kpi_growth_map.get(attr)
            growth = getattr(curr_kpi, growth_attr, None) if growth_attr else None
        elif source == "kpi_ratio":
            growth = curr_kpi.female_pct_delta_ppt

    return value, growth


def resolve_kpi_since_investment(
    cfg_entry: dict,
    report_data: ReportData,
) -> Optional[float]:
    """Resolve growth since the investment quarter for supported KPI cards."""
    source = cfg_entry["source"]
    curr = report_data.current
    kpi = report_data.current_kpi

    if source == "financial" and cfg_entry.get("metric") == "Total revenue":
        return curr.revenue_since_inv
    if (
        source == "kpi"
        and cfg_entry.get("metric")
        == "No. of loans disbursed to smallholder farmers"
    ):
        return kpi.loans_since_inv
    if (
        source == "kpi"
        and cfg_entry.get("metric")
        == "Active SaaS platform users (farmers & agents)"
    ):
        return kpi.saas_since_inv
    return None


def _kpi_metric_to_attr(metric_name: str) -> Optional[str]:
    """Translate a workbook KPI name into the matching KPIMetrics field."""
    mapping = {
        "No. of loans disbursed to smallholder farmers": "loans_disbursed",
        "Active SaaS platform users (farmers & agents)": "saas_users",
        "Number of active insurance policies": "insurance_policies",
        "Monthly active distributor partners": "distributor_partners",
        "FTE headcount": "fte_total",
        "Female FTE headcount": "fte_female",
        "Cash runway (months)": "cash_runway_months",
    }
    return mapping.get(metric_name)
