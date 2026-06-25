"""
src/chart_builder.py — Chart generation engine.

Produces investor-grade Matplotlib charts as in-memory PNG images.
Charts are sized to exactly fit the chart placeholder in the PPTX template.
"""

from __future__ import annotations

from io import BytesIO
from typing import Dict, List, Optional

import matplotlib
matplotlib.use("Agg")   # Non-interactive backend (safe for server environments)
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np

from src.calculator import ReportData, FinancialMetrics
from src.logging_config import get_logger

log = get_logger("chart_builder")

# ─── Chart dimensions match Picture 9 placeholder in the PPTX ───────────────
# Placeholder size: 5.849" wide × 1.920" tall
_CHART_WIDTH_IN  = 5.849
_CHART_HEIGHT_IN = 1.920
_CHART_DPI       = 150


class ChartBuilder:
    """
    Builds the combined revenue/EBITDA trend chart embedded in each report.

    Usage:
        builder = ChartBuilder(colors)
        img_bytes = builder.build_main_chart(report_data)
    """

    def __init__(self, colors: dict):
        self.colors = colors

    def build_main_chart(self, rd: ReportData) -> BytesIO:
        """
        Build the main quarterly performance chart.

        Shows grouped bars for Revenue and EBITDA across all actual quarters,
        with Gross Margin % as an overlay line on a secondary axis.

        Returns:
            BytesIO containing a PNG image ready for insertion into the PPTX.
        """
        # qtrs = rd.quarter_cols.actual_quarters
        # fin  = rd.all_financials

        # revenues     = [fin[q].total_revenue / 1_000 for q in qtrs]  # $M
        # ebitdas      = [fin[q].ebitda         / 1_000 for q in qtrs]  # $M
        # gross_margins = [fin[q].gross_margin   * 100  for q in qtrs]  # %
        # ebitda_margins= [fin[q].ebitda_margin  * 100  for q in qtrs]  # %

        available_qtrs = [
            q for q in rd.quarter_cols.actual_quarters
            if q in rd.all_financials
        ]

        if not available_qtrs:
            raise ValueError(
                "No financial data available for the actual quarters in the report."
            )

        qtrs = available_qtrs
        fin  = rd.all_financials

        revenues      = [fin[q].total_revenue / 1_000 for q in qtrs]  # $M
        ebitdas       = [fin[q].ebitda         / 1_000 for q in qtrs]  # $M
        gross_margins = [fin[q].gross_margin   * 100  for q in qtrs]  # %
        ebitda_margins= [fin[q].ebitda_margin  * 100  for q in qtrs]  # %

        # Short labels: 'Q1\n2025'
        labels = [q.replace(" ", "\n") for q in qtrs]

        fig, ax1 = plt.subplots(
            figsize=(_CHART_WIDTH_IN, _CHART_HEIGHT_IN),
            dpi=_CHART_DPI,
        )
        self._apply_base_style(fig, ax1)

        x     = np.arange(len(qtrs))
        width = 0.32

        # ── Revenue bars ──────────────────────────────────────────────────────
        bars1 = ax1.bar(
            x - width / 2, revenues, width,
            label="Revenue ($M)",
            color=self.colors["revenue"],
            zorder=3,
        )

        # ── EBITDA bars ───────────────────────────────────────────────────────
        bars2 = ax1.bar(
            x + width / 2, ebitdas, width,
            label="EBITDA ($M)",
            color=self.colors["ebitda"],
            zorder=3,
        )

        # Value labels on bars
        self._label_bars(ax1, bars1, fmt="{:.1f}")
        self._label_bars(ax1, bars2, fmt="{:.1f}")

        ax1.set_ylabel("USD 'M", fontsize=6, color=self.colors["text"])
        ax1.set_ylim(bottom=0, top=max(revenues) * 1.35)
        ax1.set_xticks(x)
        ax1.set_xticklabels(labels, fontsize=6.5)
        ax1.tick_params(axis="y", labelsize=6)

        # ── Gross Margin line (right axis) ────────────────────────────────────
        ax2 = ax1.twinx()
        self._apply_right_axis_style(ax2)

        line1, = ax2.plot(
            x, gross_margins,
            marker="o", markersize=3, linewidth=1.2,
            color=self.colors["gross_margin"],
            label="Gross Margin %",
            zorder=4,
        )
        line2, = ax2.plot(
            x, ebitda_margins,
            marker="s", markersize=3, linewidth=1.2,
            color=self.colors["ebitda_margin"],
            linestyle="--",
            label="EBITDA Margin %",
            zorder=4,
        )
        ax2.set_ylabel("Margin %", fontsize=6, color=self.colors["text"])
        ax2.set_ylim(bottom=0, top=max(gross_margins) * 1.5)
        ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
        ax2.tick_params(axis="y", labelsize=6)

        # ── Legend ────────────────────────────────────────────────────────────
        bars_handles    = [bars1, bars2]
        bars_labels     = ["Revenue ($M)", "EBITDA ($M)"]
        lines_handles   = [line1, line2]
        lines_labels    = ["Gross Margin %", "EBITDA Margin %"]

        leg = ax1.legend(
            bars_handles + lines_handles,
            bars_labels  + lines_labels,
            loc="upper left",
            fontsize=5.5,
            ncol=4,
            framealpha=0.8,
            edgecolor="none",
        )

        # ── Title ─────────────────────────────────────────────────────────────
        ax1.set_title(
            "Revenue & EBITDA Performance  |  USD 'M",
            fontsize=7.5,
            fontweight="bold",
            color=self.colors["text"],
            pad=4,
        )

        plt.tight_layout(pad=0.3)

        buf = BytesIO()
        fig.savefig(buf, format="png", dpi=_CHART_DPI, bbox_inches="tight",
                    facecolor=self.colors["background"])
        plt.close(fig)
        buf.seek(0)

        log.info("Main chart generated: %d quarters plotted.", len(qtrs))
        return buf

    # ─── styling helpers ──────────────────────────────────────────────────────

    def _apply_base_style(self, fig: plt.Figure, ax: plt.Axes) -> None:
        fig.patch.set_facecolor(self.colors["background"])
        ax.set_facecolor(self.colors["background"])
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_color(self.colors["grid"])
        ax.spines["bottom"].set_color(self.colors["grid"])
        ax.yaxis.grid(True, color=self.colors["grid"], linewidth=0.5, zorder=0)
        ax.tick_params(axis="x", colors=self.colors["text"])
        ax.tick_params(axis="y", colors=self.colors["text"])
        ax.yaxis.label.set_color(self.colors["text"])

    def _apply_right_axis_style(self, ax: plt.Axes) -> None:
        ax.spines["top"].set_visible(False)
        ax.spines["left"].set_visible(False)
        ax.spines["bottom"].set_visible(False)
        ax.spines["right"].set_color(self.colors["grid"])
        ax.tick_params(axis="y", colors=self.colors["text"])

    def _label_bars(
        self, ax: plt.Axes, bars, fmt: str = "{:.1f}"
    ) -> None:
        """Add value labels above each bar."""
        for bar in bars:
            h = bar.get_height()
            if h > 0:
                ax.text(
                    bar.get_x() + bar.get_width() / 2,
                    h + max(ax.get_ylim()[1] * 0.01, 0.01),
                    fmt.format(h),
                    ha="center", va="bottom",
                    fontsize=5, color=self.colors["text"],
                    zorder=5,
                )