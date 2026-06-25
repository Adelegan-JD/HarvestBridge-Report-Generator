"""
src/narrative.py - Dynamic investor narrative engine.

This module writes the report text from the calculated numbers. Nothing here
should be hardcoded to one quarter: the words should change when the data
changes.
"""

from __future__ import annotations

from src.calculator import ReportData
from src.logging_config import get_logger
from src.utils import (
    fmt_growth_sign,
    fmt_integer_comma,
    fmt_usd_m,
    improved_declined,
    pct_change,
    profit_or_loss,
    rose_fell,
)

log = get_logger("narrative")


class NarrativeContent:
    """
    A simple container for the text sections placed into the PowerPoint.

    Each attribute maps to one placeholder or table section in the template.
    """

    __slots__ = (
        "company_header",
        "quarterly_update",
        "valuation_update",
        "outlook",
        "footer",
    )

    def __init__(self):
        self.company_header = ""
        self.quarterly_update = ""
        self.valuation_update = ""
        self.outlook = ""
        self.footer = ""


class NarrativeEngine:
    """
    Turns calculated report data into investor-facing written commentary.

    The company configuration supplies stable facts, such as company name and
    valuation. ReportData supplies quarter-specific numbers.
    """

    def __init__(self, company_config: dict):
        self.co = company_config

    def generate(self, rd: ReportData) -> NarrativeContent:
        """Create every text section needed by the PowerPoint report."""
        content = NarrativeContent()
        content.company_header = self._company_header(rd)
        content.quarterly_update = self._quarterly_update(rd)
        content.valuation_update = self._valuation_update(rd)
        content.outlook = self._outlook(rd)
        content.footer = self._footer(rd)
        log.info("Narrative generated for %s", rd.report_quarter)
        return content

    def _company_header(self, rd: ReportData) -> str:
        """Write the short company line shown at the top of the report."""
        co = self.co
        return (
            f"{co['name']} - {co['fund_label']} - "
            f"{co['fund_stake_pct']}% of Fund value"
        )

    def _quarterly_update(self, rd: ReportData) -> str:
        """
        Write the main quarterly update.

        It is built from three smaller paragraphs so each topic stays readable.
        """
        paragraphs = [
            self._para_revenue(rd),
            self._para_profitability(rd),
            self._para_workforce(rd),
        ]
        return "\n\n".join(paragraph for paragraph in paragraphs if paragraph)

    def _para_revenue(self, rd: ReportData) -> str:
        """Explain revenue performance and the main operating drivers."""
        co = self.co
        current = rd.current
        kpi = rd.current_kpi
        quarter = rd.report_quarter

        revenue_text = f"USD {current.total_revenue / 1_000:.1f}M"

        # Year-on-year compares to the same quarter last year.
        if current.revenue_yoy is not None and rd.yoy:
            yoy_text = (
                f"up {abs(current.revenue_yoy) * 100:.1f}% year-on-year "
                f"versus {rd.yoy.quarter}"
            )
        else:
            yoy_text = "with no prior-year comparative available"

        # Quarter-on-quarter compares to the immediately previous quarter.
        if current.revenue_qoq is not None and rd.prior:
            direction = "up" if current.revenue_qoq >= 0 else "down"
            qoq_text = (
                f"{direction} {abs(current.revenue_qoq) * 100:.1f}% "
                f"quarter-on-quarter versus {rd.prior.quarter}"
            )
        else:
            qoq_text = ""

        comparison = yoy_text + (f" and {qoq_text}" if qoq_text else "")

        loan_sentence = ""
        if kpi.loans_disbursed is not None:
            loan_sentence = (
                "Growth was driven by continued expansion of the loan book, "
                f"with {fmt_integer_comma(kpi.loans_disbursed)} loans "
                "disbursed to smallholder farmers in the quarter"
            )
            if kpi.loans_qoq is not None:
                loan_sentence += f" ({fmt_growth_sign(kpi.loans_qoq, 0)} QoQ)"
            if kpi.distributor_new and kpi.distributor_new > 0:
                new_partners = int(kpi.distributor_new)
                plural = "s" if new_partners > 1 else ""
                loan_sentence += (
                    ", alongside SaaS subscription growth as "
                    f"{new_partners} new distributor partner{plural} "
                    "were onboarded"
                )
            loan_sentence += "."

        insurance_sentence = ""
        if (
            rd.yoy
            and current.insurance_commissions > 0
            and rd.yoy.insurance_commissions > 0
        ):
            insurance_yoy = pct_change(
                current.insurance_commissions,
                rd.yoy.insurance_commissions,
            )
            if insurance_yoy is not None:
                insurance_sentence = (
                    "Insurance commissions grew "
                    f"{abs(insurance_yoy) * 100:.1f}% YoY as the embedded "
                    "crop insurance product deepened penetration across the "
                    "existing borrower base."
                )

        parts = [
            (
                f"In {quarter}, {co['name']} generated {revenue_text} in "
                f"total revenue, {comparison}."
            ),
            loan_sentence,
            insurance_sentence,
        ]
        return " ".join(part for part in parts if part).strip()

    def _para_profitability(self, rd: ReportData) -> str:
        """Explain gross profit, margin movement, EBITDA, and net income."""
        current = rd.current
        net_label, net_abs = profit_or_loss(current.net_income)
        gross_margin_pct = current.gross_margin * 100
        ebitda_margin_pct = current.ebitda_margin * 100
        margin_trend = improved_declined(current.gross_margin_delta_bps_yoy)

        margin_delta = ""
        if current.gross_margin_delta_bps_yoy is not None:
            direction = "up" if current.gross_margin_delta_bps_yoy >= 0 else "down"
            margin_delta = (
                f" - {direction} "
                f"{abs(current.gross_margin_delta_bps_yoy):.0f} basis points "
                "year-on-year"
            )

        ebitda_direction = rose_fell(
            current.ebitda_qoq
            if current.ebitda_qoq is not None
            else current.ebitda_yoy
        )

        net_compare = ""
        if rd.yoy:
            yoy_label, yoy_abs = profit_or_loss(rd.yoy.net_income)
            net_compare = (
                f", compared to a {yoy_label} of USD {yoy_abs:.0f}K "
                f"in {rd.yoy.quarter}"
            )

        return (
            f"Profitability {margin_trend}. Gross profit reached "
            f"{fmt_usd_m(current.gross_profit)}, reflecting a gross margin of "
            f"{gross_margin_pct:.1f}%{margin_delta}. EBITDA {ebitda_direction} "
            f"to USD {current.ebitda:.0f}K ({ebitda_margin_pct:.1f}% margin), "
            f"and the company recorded {net_label} of USD {net_abs:.0f}K"
            f"{net_compare}. The margin trajectory reflects operating leverage "
            "on the fixed technology infrastructure base as loan volumes scaled."
        )

    def _para_workforce(self, rd: ReportData) -> str:
        """Explain workforce size, female representation, and cash runway."""
        kpi = rd.current_kpi
        parts = []

        if kpi.fte_total is not None:
            sentence = f"Workforce stood at {int(kpi.fte_total)} FTE"
            if kpi.female_pct is not None:
                sentence += (
                    f" with {kpi.female_pct * 100:.1f}% female representation"
                )
            parts.append(sentence + ".")

        if kpi.cash_runway_months is not None:
            runway = int(kpi.cash_runway_months)
            quality = "strong" if runway >= 18 else "adequate" if runway >= 12 else "tight"
            parts.append(f"Cash runway remains {quality} at {runway} months.")

        return " ".join(parts)

    def _valuation_update(self, rd: ReportData) -> str:
        """
        Explain the current valuation and ownership position.

        These values come from config.COMPANY because they are investment facts,
        not quarterly workbook metrics.
        """
        co = self.co
        return (
            f"{co['name']} is currently valued at USD {co['valuation_usd_m']:.1f}M "
            f"(post-money {co['series']}, {co['investment_quarter']}). "
            f"{co['alitheia_firm']} invested USD {co['invested_usd_m']:.1f}M "
            f"as {co['series']} lead, acquiring a {co['fund_stake_pct']:.1f}% "
            f"stake. NAV is marked at USD {co['nav_usd_m']:.1f}M "
            f"({co['cost_multiple']:.1f}x cost), reflecting sustained EBITDA "
            "growth and the company's first profitable quarters. No active exit "
            "process is underway; the investment is expected to be held for "
            f"{co['exit_horizon_years']} years with a target exit via "
            f"{co['exit_target']}."
        )

    def _outlook(self, rd: ReportData) -> str:
        """Write forward-looking commentary based on current performance."""
        co = self.co
        current = rd.current
        kpi = rd.current_kpi
        quarter = rd.report_quarter

        net_label, net_abs = profit_or_loss(current.net_income)
        if current.net_income >= 0:
            milestone = (
                f"In {quarter}, {co['name']} delivered {net_label} of "
                f"USD {net_abs:.0f}K, continuing the company's trajectory of "
                "profitable, capital-efficient scale. Improving gross margins, "
                "disciplined operating expense management, and declining FX "
                "losses are supporting durable performance."
            )
        else:
            milestone = (
                f"In {quarter}, {co['name']} recorded a {net_label} of "
                f"USD {net_abs:.0f}K. Management remains focused on the path "
                "to profitability through operating leverage on the technology "
                "infrastructure base."
            )

        portfolio_quality = ""
        par30 = co.get("par30_ratio_pct")
        par_avg = co.get("par30_sector_avg_pct")
        if par30 and par_avg:
            portfolio_quality = (
                "The credit book continues to perform above peer benchmarks. "
                f"PAR>30 of {par30:.1f}% compares favourably to a "
                f"{par_avg:.0f}% sector average, underpinned by the embedded "
                "crop insurance product which has reduced weather-related "
                "default risk. "
            )

        if kpi.saas_users is not None:
            portfolio_quality += (
                "SaaS and insurance revenue streams, serving "
                f"{kpi.saas_users / 1_000:.0f}K active users, provide growing "
                "non-credit income that reduces earnings volatility."
            )

        forward = (
            "Looking ahead, management is focused on scaling loan disbursements "
            f"toward {fmt_integer_comma(co.get('loan_target_annual', 200_000))} "
            "annually by FY2027, deepening Kenya market penetration, and "
            "extending the SaaS platform to a broader distributor network. "
            f"{co['alitheia_firm']} continues to support gender lens reporting, "
            "board-level governance, and the company's path to a "
            f"{co.get('next_raise', 'Series C raise')}."
        )

        paragraphs = [milestone, portfolio_quality.strip(), forward]
        return "\n\n".join(paragraph for paragraph in paragraphs if paragraph)

    def _footer(self, rd: ReportData) -> str:
        """Write the confidentiality footer for the report."""
        co = self.co
        return (
            f"{co['alitheia_firm']}, {co['report_title']}: "
            f"{rd.report_quarter} | Private and confidential"
        )
