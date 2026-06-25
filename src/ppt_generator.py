"""
src/ppt_generator.py — PowerPoint report generation engine.

Opens the template PPTX (which contains {{PLACEHOLDER}} tokens), replaces
every token with computed values, injects the chart image, and returns the
completed report as bytes.

Formatting (font size, colour, bold, alignment) is preserved in full.
The template is never modified on disk — all work is in memory.
"""

from __future__ import annotations

import copy
import io
import logging
from pathlib import Path
from typing import Optional

from pptx import Presentation
from pptx.util import Emu
from lxml import etree

from src.calculator import ReportData, resolve_kpi_value, resolve_kpi_since_investment
from src.narrative import NarrativeContent
from src.logging_config import get_logger
from src.utils import fmt_kpi, fmt_growth_sign

log = get_logger("ppt_generator")

# lxml namespace helpers
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

def _qn(tag: str) -> str:
    """Return a qualified name for the DrawingML namespace."""
    return f"{{{_NS_A}}}{tag}"


# ─────────────────────────────────────────────────────────────────────────────
# PPT GENERATOR
# ─────────────────────────────────────────────────────────────────────────────

class PPTGenerator:
    """
    Generates the final investor report PPTX from:
      - A template PPTX with {{PLACEHOLDER}} tokens
      - A fully-computed ReportData object
      - A NarrativeContent object
      - A chart image (BytesIO PNG)

    Usage:
        gen = PPTGenerator(shape_map, kpi_display_config, placeholder_tokens)
        pptx_bytes = gen.generate(template_path, report_data, narrative, chart_img)
    """

    def __init__(
        self,
        shape_map:         dict,
        kpi_display_config: list,
        placeholder_map:   dict,
    ):
        self.shape_map  = shape_map
        self.kpi_cfg    = kpi_display_config
        self.ph         = placeholder_map   # logical_name → "{{TOKEN}}"

    def generate(
        self,
        template_path: Path,
        report_data:   ReportData,
        narrative:     NarrativeContent,
        chart_img:     io.BytesIO,
    ) -> bytes:
        """
        Build the complete report.

        Args:
            template_path: Path to the .pptx template with placeholder tokens.
            report_data:   Fully-computed metrics.
            narrative:     Generated narrative text sections.
            chart_img:     PNG chart as BytesIO.

        Returns:
            Raw bytes of the completed PPTX file.
        """
        log.info("Opening template: %s", template_path)
        prs  = Presentation(str(template_path))
        slide = prs.slides[0]

        # Build the context dictionary: token → replacement value
        context = self._build_context(report_data, narrative)
        log.debug("Replacement context has %d entries.", len(context))

        # Replace all {{PLACEHOLDER}} tokens across the entire slide
        self._apply_context(slide, context)

        # Populate the KPI table directly (value + label on separate lines)
        self._populate_kpi_table(slide, report_data)

        # Inject the chart image, replacing the chart placeholder picture
        self._inject_chart(slide, chart_img)

        # Serialise to bytes
        buf = io.BytesIO()
        prs.save(buf)
        buf.seek(0)

        log.info("Report generated successfully for quarter: %s", report_data.report_quarter)
        return buf.read()

    # ─── context building ─────────────────────────────────────────────────────

    def _build_context(
        self, rd: ReportData, narrative: NarrativeContent
    ) -> dict:
        """Build the token → replacement-string dictionary."""
        return {
            self.ph["COMPANY_HEADER"]:   narrative.company_header,
            self.ph["QUARTERLY_UPDATE"]: narrative.quarterly_update,
            self.ph["VALUATION_UPDATE"]: narrative.valuation_update,
            self.ph["OUTLOOK"]:          narrative.outlook,
            self.ph["FOOTER"]:           narrative.footer,
            # KPI tokens are handled by _populate_kpi_table to support line-breaks
        }

    # ─── slide-wide token replacement ────────────────────────────────────────

    def _apply_context(self, slide, context: dict) -> None:
        """
        Walk every text frame on the slide and replace tokens.

        For single-line tokens: replaces within the run in place.
        For multi-paragraph tokens: rebuilds the text frame content
        while preserving the formatting of the first run.
        """
        for shape in slide.shapes:
            if shape.has_text_frame:
                self._replace_in_textframe(shape.text_frame, context)
            elif shape.shape_type == 19:    # TABLE
                for row in shape.table.rows:
                    for cell in row.cells:
                        self._replace_in_textframe(cell.text_frame, context)

    def _replace_in_textframe(self, tf, context: dict) -> None:
        """Replace tokens in a single TextFrame."""
        for token, replacement in context.items():
            # Check if this text frame contains ONLY this token
            full_text = tf.text.strip()
            if full_text == token:
                # Full-frame multi-paragraph replacement
                self._set_textframe_content(tf, replacement)
                return   # Token consumed — exit

            # Simple in-run replacement (single-line)
            replaced = False
            for para in tf.paragraphs:
                # Merge all runs to handle split tokens
                all_runs_text = "".join(r.text for r in para.runs)
                if token in all_runs_text:
                    self._replace_in_paragraph(para, token, replacement)
                    replaced = True
            if replaced:
                return

    def _replace_in_paragraph(self, para, token: str, replacement: str) -> None:
        """
        Replace token inside a paragraph's runs.
        Consolidates all runs into one to avoid split-token issues.
        """
        if not para.runs:
            return

        # Get combined text
        combined = "".join(r.text for r in para.runs)
        if token not in combined:
            return

        new_text = combined.replace(token, replacement)

        # Preserve formatting of the first run, blank the rest
        first_run = para.runs[0]
        first_run.text = new_text
        for run in para.runs[1:]:
            run.text = ""

    # ─── multi-paragraph text frame replacement ───────────────────────────────

    def _set_textframe_content(self, tf, text: str) -> None:
        """
        Replace the entire content of a TextFrame with multi-paragraph text.

        The formatting (font size, colour, bold, alignment) of the first run
        in the first paragraph is used as the template for all new runs.

        Args:
            tf:   python-pptx TextFrame object.
            text: Replacement text. Use '\\n' for line breaks within a paragraph,
                  '\\n\\n' for a new paragraph.
        """
        # ── capture format from existing first run ────────────────────────────
        rPr_template = None
        pPr_template = None
        first_para   = tf.paragraphs[0] if tf.paragraphs else None

        if first_para:
            pPr = first_para._p.find(_qn("pPr"))
            if pPr is not None:
                pPr_template = copy.deepcopy(pPr)
            if first_para.runs:
                rPr = first_para.runs[0]._r.find(_qn("rPr"))
                if rPr is not None:
                    rPr_template = copy.deepcopy(rPr)

        # ── clear all existing paragraphs from the txBody ────────────────────
        txBody = tf._txBody
        for p_elem in txBody.findall(_qn("p")):
            txBody.remove(p_elem)

        # ── split text: double newline → paragraph break, single → soft break ─
        paragraphs = text.split("\n\n")

        for para_text in paragraphs:
            p_elem = etree.Element(_qn("p"))

            # Paragraph properties
            if pPr_template is not None:
                p_elem.append(copy.deepcopy(pPr_template))

            # Within each paragraph, split on single \n for soft line breaks
            lines = para_text.split("\n")
            for line_idx, line in enumerate(lines):
                if line_idx > 0:
                    # Insert a soft line break element
                    br_elem = etree.SubElement(p_elem, _qn("br"))
                    if rPr_template is not None:
                        br_elem.append(copy.deepcopy(rPr_template))

                if line:
                    r_elem = etree.SubElement(p_elem, _qn("r"))
                    if rPr_template is not None:
                        r_elem.append(copy.deepcopy(rPr_template))
                    t_elem = etree.SubElement(r_elem, _qn("t"))
                    t_elem.text = line
                    # xml:space="preserve" for leading/trailing spaces
                    t_elem.set(
                        "{http://www.w3.org/XML/1998/namespace}space", "preserve"
                    )

            txBody.append(p_elem)

    # ─── KPI table population ─────────────────────────────────────────────────

    def _populate_kpi_table(self, slide, rd: ReportData) -> None:
        """
        Fill the Company Impact KPI table (typically Table 6 / index 5).

        Row 0 — KPI value + label (value on first line, label on second)
        Row 1 — QoQ or YoY growth rate
        Row 2 — Growth since investment
        """
        kpi_shape = self._find_shape(slide, "kpi_table")
        if kpi_shape is None:
            log.warning("KPI table shape not found; skipping KPI population.")
            return

        tbl = kpi_shape.table

        for col_offset, cfg in enumerate(self.kpi_cfg):
            col = col_offset + 1    # Column 0 is the header/label column

            if col >= len(tbl.columns):
                log.warning("KPI config has more entries than table columns.")
                break

            # ── row 0: value + label ─────────────────────────────────────────
            value, growth = resolve_kpi_value(cfg, rd)
            label = cfg["label"].replace("{quarter}", rd.report_quarter)

            if value is not None:
                formatted_value = fmt_kpi(value, cfg["format"])
            else:
                formatted_value = "N/A"

            if len(tbl.rows) > 0:
                cell = tbl.cell(0, col)
                self._set_kpi_cell(cell, formatted_value, label)

            # ── row 1: QoQ / YoY growth ──────────────────────────────────────
            if len(tbl.rows) > 1:
                cell = tbl.cell(1, col)
                if growth is not None:
                    if cfg.get("source") == "kpi_ratio" and cfg.get("growth_type") == "qoq":
                        # female_pct_delta_ppt is in ppt, not fraction
                        growth_str = (
                            f"+{growth:.1f}ppt" if growth >= 0 else f"{growth:.1f}ppt"
                        )
                    else:
                        growth_str = fmt_growth_sign(growth, decimals=0)
                else:
                    growth_str = "N/A"
                self._set_single_run_text(cell.text_frame, growth_str)

            # ── row 2: since-investment growth ───────────────────────────────
            if len(tbl.rows) > 2:
                cell = tbl.cell(2, col)
                since_inv = resolve_kpi_since_investment(cfg, rd)
                if since_inv is not None:
                    since_str = fmt_growth_sign(since_inv, decimals=0)
                else:
                    since_str = "N/A"
                self._set_single_run_text(cell.text_frame, since_str)

    def _set_kpi_cell(self, cell, value_str: str, label_str: str) -> None:
        """
        Set a KPI cell to display 'VALUE\\nLABEL' using a soft line break,
        preserving the existing cell formatting.
        """
        tf     = cell.text_frame
        txBody = tf._txBody

        # Capture first run's formatting
        rPr_template = None
        pPr_template = None
        if tf.paragraphs:
            first_p = tf.paragraphs[0]
            pPr = first_p._p.find(_qn("pPr"))
            if pPr is not None:
                pPr_template = copy.deepcopy(pPr)
            if first_p.runs:
                rPr = first_p.runs[0]._r.find(_qn("rPr"))
                if rPr is not None:
                    rPr_template = copy.deepcopy(rPr)

        # Clear existing paragraphs
        for p in txBody.findall(_qn("p")):
            txBody.remove(p)

        # Build single paragraph: VALUE <br/> LABEL
        p_elem = etree.Element(_qn("p"))
        if pPr_template is not None:
            p_elem.append(copy.deepcopy(pPr_template))

        # Value run
        r1 = etree.SubElement(p_elem, _qn("r"))
        if rPr_template is not None:
            r1.append(copy.deepcopy(rPr_template))
        t1 = etree.SubElement(r1, _qn("t"))
        t1.text = value_str

        # Soft line break
        br = etree.SubElement(p_elem, _qn("br"))
        if rPr_template is not None:
            br.append(copy.deepcopy(rPr_template))

        # Label run
        r2 = etree.SubElement(p_elem, _qn("r"))
        if rPr_template is not None:
            r2.append(copy.deepcopy(rPr_template))
        t2 = etree.SubElement(r2, _qn("t"))
        t2.text = label_str

        txBody.append(p_elem)

    def _set_single_run_text(self, tf, text: str) -> None:
        """Set the entire TextFrame to a single line of text, preserving formatting."""
        self._set_textframe_content(tf, text)

    # ─── chart injection ──────────────────────────────────────────────────────

    def _inject_chart(self, slide, chart_img: io.BytesIO) -> None:
        """
        Replace the existing chart Picture placeholder with the new chart PNG.

        Preserves the exact position and size of the original placeholder.
        """
        chart_shape = self._find_shape(slide, "chart_picture")
        if chart_shape is None:
            log.warning("Chart picture placeholder not found; chart will not be inserted.")
            return

        # Capture position and size before removal
        left   = chart_shape.left
        top    = chart_shape.top
        width  = chart_shape.width
        height = chart_shape.height

        # Remove the existing picture from the slide XML
        sp_elem = chart_shape._element
        sp_parent = sp_elem.getparent()
        if sp_parent is not None:
            sp_parent.remove(sp_elem)
            log.debug("Removed existing chart picture placeholder.")

        # Add the new picture at the same position
        chart_img.seek(0)
        slide.shapes.add_picture(
            chart_img,
            left=left, top=top,
            width=width, height=height,
        )
        log.info(
            "Chart injected at position (%d, %d), size (%d × %d) EMU.",
            left, top, width, height,
        )

    # ─── shape lookup ─────────────────────────────────────────────────────────

    def _find_shape(self, slide, role: str):
        """
        Find a shape on the slide by its logical role.

        Tries name-based lookup first (more robust), falls back to index.
        Returns None if not found.
        """
        cfg = self.shape_map.get(role)
        if cfg is None:
            log.error("Unknown shape role: '%s'", role)
            return None

        target_name  = cfg.get("name", "")
        fallback_idx = cfg.get("index", -1)

        # Name-based lookup
        for shape in slide.shapes:
            if shape.name == target_name:
                return shape

        # Index-based fallback
        shapes = list(slide.shapes)
        if 0 <= fallback_idx < len(shapes):
            log.debug(
                "Shape '%s' not found by name; using index %d.", target_name, fallback_idx
            )
            return shapes[fallback_idx]

        log.warning(
            "Shape role '%s' (name='%s', index=%d) not found on slide.",
            role, target_name, fallback_idx,
        )
        return None