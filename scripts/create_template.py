"""
scripts/create_template.py — One-time template setup script.

Converts an existing HarvestBridge quarterly report PPTX into a reusable
template with {{PLACEHOLDER}} tokens.

Run ONCE during initial setup:

    python scripts/create_template.py \
        "path/to/HarvestBridge_Q1_2026_Report.pptx" \
        "templates/HarvestBridge_Template.pptx"

The output template is then used by the main application for all future quarters.
Formatting (fonts, colours, table backgrounds) is fully preserved.
"""

from __future__ import annotations

import argparse
import copy
import sys
from pathlib import Path

# Allow running from project root
sys.path.insert(0, str(Path(__file__).parent.parent))

from pptx import Presentation
from pptx.util import Pt
from lxml import etree

from config import SHAPE_MAP, PLACEHOLDER
from src.ppt_generator import _qn
from src.logging_config import get_logger

log = get_logger("create_template")


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _capture_run_format(tf) -> tuple:
    """
    Return (rPr_copy, pPr_copy) from the first run/paragraph in a TextFrame.
    Returns (None, None) if the frame is empty.
    """
    rPr = pPr = None
    if tf.paragraphs:
        p = tf.paragraphs[0]
        pPr_elem = p._p.find(_qn("pPr"))
        if pPr_elem is not None:
            pPr = copy.deepcopy(pPr_elem)
        if p.runs:
            rPr_elem = p.runs[0]._r.find(_qn("rPr"))
            if rPr_elem is not None:
                rPr = copy.deepcopy(rPr_elem)
    return rPr, pPr


def _set_single_token(tf, token: str) -> None:
    """
    Replace the entire TextFrame content with a single placeholder token
    in one run, preserving the original run formatting.
    """
    rPr, pPr = _capture_run_format(tf)
    txBody    = tf._txBody

    # Remove all existing paragraphs
    for p in txBody.findall(_qn("p")):
        txBody.remove(p)

    # Build a minimal single-paragraph / single-run structure
    p_elem = etree.Element(_qn("p"))
    if pPr is not None:
        p_elem.append(copy.deepcopy(pPr))

    r_elem = etree.SubElement(p_elem, _qn("r"))
    if rPr is not None:
        r_elem.append(copy.deepcopy(rPr))

    t_elem = etree.SubElement(r_elem, _qn("t"))
    t_elem.text = token

    txBody.append(p_elem)
    log.debug("Set token '%s' in text frame.", token)


def _find_shape(slide, role: str):
    """Find a shape by logical role using SHAPE_MAP."""
    cfg = SHAPE_MAP.get(role, {})
    name  = cfg.get("name", "")
    index = cfg.get("index", -1)

    for shape in slide.shapes:
        if shape.name == name:
            return shape

    shapes = list(slide.shapes)
    if 0 <= index < len(shapes):
        return shapes[index]

    log.warning("Shape role '%s' not found.", role)
    return None


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def create_template(input_path: Path, output_path: Path) -> None:
    """
    Transform an existing quarterly report PPTX into a reusable template.

    Each section that changes between quarters gets a {{PLACEHOLDER}} token.
    Static elements (logos, rating table labels, description body) are left
    unchanged so they carry forward without modification.
    """
    print(f"Opening source: {input_path}")
    prs   = Presentation(str(input_path))
    slide = prs.slides[0]

    # ── 1. Company header (TextBox) ───────────────────────────────────────────
    shape = _find_shape(slide, "company_header")
    if shape and shape.has_text_frame:
        _set_single_token(shape.text_frame, PLACEHOLDER["COMPANY_HEADER"])
        print("  ✓ Company header → {{COMPANY_HEADER}}")

    # ── 2. KPI Impact table ───────────────────────────────────────────────────
    shape = _find_shape(slide, "kpi_table")
    if shape and shape.shape_type == 19:
        tbl = shape.table
        kpi_tokens = [
            (PLACEHOLDER["KPI_1"], PLACEHOLDER["KPI_1_QOQ"], PLACEHOLDER["KPI_1_SINCE_INV"]),
            (PLACEHOLDER["KPI_2"], PLACEHOLDER["KPI_2_QOQ"], PLACEHOLDER["KPI_2_SINCE_INV"]),
            (PLACEHOLDER["KPI_3"], PLACEHOLDER["KPI_3_QOQ"], PLACEHOLDER["KPI_3_SINCE_INV"]),
            (PLACEHOLDER["KPI_4"], PLACEHOLDER["KPI_4_QOQ"], PLACEHOLDER["KPI_4_SINCE_INV"]),
        ]
        for col_offset, (tok_val, tok_qoq, tok_inv) in enumerate(kpi_tokens):
            col = col_offset + 1
            if col < len(tbl.columns):
                if len(tbl.rows) > 0:
                    _set_single_token(tbl.cell(0, col).text_frame, tok_val)
                if len(tbl.rows) > 1:
                    _set_single_token(tbl.cell(1, col).text_frame, tok_qoq)
                if len(tbl.rows) > 2:
                    _set_single_token(tbl.cell(2, col).text_frame, tok_inv)
        print("  ✓ KPI table → {{KPI_1}}…{{KPI_4_SINCE_INV}}")

    # ── 3. Quarterly Update table ─────────────────────────────────────────────
    shape = _find_shape(slide, "quarterly_update_table")
    if shape and shape.shape_type == 19:
        tbl = shape.table
        if len(tbl.rows) > 1:
            _set_single_token(tbl.cell(1, 0).text_frame, PLACEHOLDER["QUARTERLY_UPDATE"])
        print("  ✓ Quarterly Update → {{QUARTERLY_UPDATE}}")

    # ── 4. Valuation Update table ─────────────────────────────────────────────
    shape = _find_shape(slide, "valuation_table")
    if shape and shape.shape_type == 19:
        tbl = shape.table
        if len(tbl.rows) > 1:
            _set_single_token(tbl.cell(1, 0).text_frame, PLACEHOLDER["VALUATION_UPDATE"])
        print("  ✓ Valuation Update → {{VALUATION_UPDATE}}")

    # ── 5. Outlook table ──────────────────────────────────────────────────────
    shape = _find_shape(slide, "outlook_table")
    if shape and shape.shape_type == 19:
        tbl = shape.table
        if len(tbl.rows) > 1:
            _set_single_token(tbl.cell(1, 0).text_frame, PLACEHOLDER["OUTLOOK"])
        print("  ✓ Outlook → {{OUTLOOK}}")

    # ── 6. Footer (TextBox) ───────────────────────────────────────────────────
    shape = _find_shape(slide, "footer")
    if shape and shape.has_text_frame:
        _set_single_token(shape.text_frame, PLACEHOLDER["FOOTER"])
        print("  ✓ Footer → {{FOOTER}}")

    # ── Save ──────────────────────────────────────────────────────────────────
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    print(f"\n✅ Template saved to: {output_path}")
    print(
        "\nNext steps:\n"
        "  1. Launch the app:  streamlit run app.py\n"
        "  2. Upload an Excel workbook and click 'Generate Report'.\n"
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Create HarvestBridge PPTX template with placeholder tokens."
    )
    parser.add_argument("input",  help="Source PPTX (e.g. HarvestBridge_Q1_2026_Report.pptx)")
    parser.add_argument("output", help="Template output path (e.g. templates/HarvestBridge_Template.pptx)")
    args = parser.parse_args()

    create_template(Path(args.input), Path(args.output))