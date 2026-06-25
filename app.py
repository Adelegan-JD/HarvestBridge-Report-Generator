# """
# app.py — Streamlit UI for the HarvestBridge Portfolio Monitoring Tool.
# """

# import io
# import tempfile
# from pathlib import Path

# import streamlit as st

# import config
# from src.logging_config import setup_logging, get_logger
# from src.data_loader import DataLoader
# from src.validation import Validator
# from src.calculator import MetricCalculator
# from src.narrative import NarrativeEngine
# from src.chart_builder import ChartBuilder
# from src.ppt_generator import PPTGenerator
# from src.utils import sanitize_filename

# # ── logging ──────────────────────────────────────────────────────────────────
# setup_logging(config.LOG_DIR, config.LOG_LEVEL)
# log = get_logger("app")

# # ── page config ───────────────────────────────────────────────────────────────
# st.set_page_config(
#     page_title="HarvestBridge Report Generator",
#     page_icon="🌾",
#     layout="centered",
# )

# # ── header ────────────────────────────────────────────────────────────────────
# st.title("🌾 HarvestBridge Portfolio Report Generator")
# st.caption(
#     "Alitheia Capital  ·  Agri-Fintech Portfolio Monitoring  ·  Confidential"
# )
# st.divider()

# # ── template check ────────────────────────────────────────────────────────────
# if not config.TEMPLATE_PATH.exists():
#     st.error(
#         f"**Template not found:** `{config.TEMPLATE_PATH}`\n\n"
#         "Run the one-time setup script first:\n"
#         "```\n"
#         "python scripts/create_template.py "
#         "HarvestBridge_Q1_2026_Report.pptx "
#         "templates/HarvestBridge_Template.pptx\n"
#         "```"
#     )
#     st.stop()

# # ── file upload ───────────────────────────────────────────────────────────────
# st.subheader("1. Upload Quarterly Data")
# uploaded = st.file_uploader(
#     "Upload the HarvestBridge Excel workbook (.xlsx)",
#     type=["xlsx"],
#     help="Must contain sheets: 'Financial Performance' and 'KPI Dashboard'.",
# )

# if not uploaded:
#     st.info("Upload the Excel workbook to begin.")
#     st.stop()

# st.success(f"File received: **{uploaded.name}**")

# # ── validation ────────────────────────────────────────────────────────────────
# st.subheader("2. Validation")

# # Write to temp file (pptx/pandas need a real path)
# with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
#     tmp.write(uploaded.read())
#     tmp_path = Path(tmp.name)

# validator = Validator(
#     fin_sheet=config.SHEET_FINANCIAL,
#     kpi_sheet=config.SHEET_KPI,
#     required_financial_metrics=config.REQUIRED_FINANCIAL_METRICS,
#     required_kpi_metrics=config.REQUIRED_KPI_METRICS,
# )

# with st.spinner("Validating workbook…"):
#     val_report = validator.validate(tmp_path)

# # Display validation results
# errors   = val_report.errors()
# warnings = val_report.warnings()
# infos    = val_report.infos()

# if errors:
#     for e in errors:
#         st.error(f"**{e.category}:** {e.message}" + (f"\n\n_{e.detail}_" if e.detail else ""))
#     tmp_path.unlink(missing_ok=True)
#     st.stop()

# if warnings:
#     with st.expander(f"⚠️ {len(warnings)} warning(s) — click to review"):
#         for w in warnings:
#             st.warning(f"**{w.category}:** {w.message}" + (f"\n\n_{w.detail}_" if w.detail else ""))

# st.success(f"✅ {val_report.summary()}")

# # ── generate report ───────────────────────────────────────────────────────────
# st.subheader("3. Generate Report")

# if st.button("🚀 Generate Investor Report", type="primary", use_container_width=True):

#     progress = st.progress(0, text="Loading data…")

#     try:
#         # Step 1 — Load
#         loader  = DataLoader()
#         raw     = loader.load(tmp_path, config.SHEET_FINANCIAL, config.SHEET_KPI)
#         progress.progress(20, text="Computing metrics…")

#         # Step 2 — Calculate
#         calc        = MetricCalculator(config.KPI_DISPLAY_CONFIG, config.COMPANY["investment_quarter"])
#         report_data = calc.compute(raw)
#         progress.progress(40, text="Writing narrative…")

#         # Step 3 — Narrative
#         engine    = NarrativeEngine(config.COMPANY)
#         narrative = engine.generate(report_data)
#         progress.progress(60, text="Rendering chart…")

#         # Step 4 — Chart
#         chart_builder = ChartBuilder(config.CHART_COLORS)
#         chart_img     = chart_builder.build_main_chart(report_data)
#         progress.progress(75, text="Building PowerPoint…")

#         # Step 5 — PPT
#         generator  = PPTGenerator(config.SHAPE_MAP, config.KPI_DISPLAY_CONFIG, config.PLACEHOLDER)
#         pptx_bytes = generator.generate(config.TEMPLATE_PATH, report_data, narrative, chart_img)
#         progress.progress(95, text="Finalising…")

#         # Step 6 — Clean up temp file
#         tmp_path.unlink(missing_ok=True)
#         progress.progress(100, text="Done!")

#         # ── metrics summary ───────────────────────────────────────────────────
#         st.divider()
#         st.subheader(f"📊 Metrics Summary — {report_data.report_quarter}")

#         c = report_data.current
#         kp = report_data.current_kpi

#         col1, col2, col3, col4 = st.columns(4)
#         col1.metric(
#             "Revenue",
#             f"${c.total_revenue/1000:.1f}M",
#             f"{c.revenue_yoy*100:+.1f}% YoY" if c.revenue_yoy else None,
#         )
#         col2.metric(
#             "Gross Margin",
#             f"{c.gross_margin*100:.1f}%",
#             f"{c.gross_margin_delta_bps_yoy:.0f}bps YoY" if c.gross_margin_delta_bps_yoy else None,
#         )
#         col3.metric(
#             "EBITDA",
#             f"${c.ebitda:.0f}K",
#             f"{c.ebitda_qoq*100:+.1f}% QoQ" if c.ebitda_qoq else None,
#         )
#         col4.metric(
#             "Net Income / (Loss)",
#             f"${c.net_income:.0f}K",
#             f"{c.net_income_qoq*100:+.1f}% QoQ" if c.net_income_qoq else None,
#         )

#         if kp.loans_disbursed:
#             st.metric("Loans Disbursed", f"{int(kp.loans_disbursed):,}",
#                       f"{kp.loans_qoq*100:+.0f}% QoQ" if kp.loans_qoq else None)

#         # ── download button ───────────────────────────────────────────────────
#         st.divider()
#         filename = f"HarvestBridge_{sanitize_filename(report_data.report_quarter)}_Report.pptx"
#         st.download_button(
#             label="⬇️ Download Report (.pptx)",
#             data=pptx_bytes,
#             file_name=filename,
#             mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
#             use_container_width=True,
#             type="primary",
#         )

#         log.info("Report delivered to user: %s", filename)

#     except Exception as exc:
#         progress.empty()
#         log.exception("Report generation failed.")
#         st.error(f"**Report generation failed:** {exc}")
#         tmp_path.unlink(missing_ok=True)

# else:
#     # Clean up temp file if user hasn't clicked generate yet
#     pass   # Keep file for when they do click


# app.py
"""
app.py — Streamlit UI for the HarvestBridge Portfolio Monitoring Tool.
"""

import io
import tempfile
from pathlib import Path

import streamlit as st

import config
from src.logging_config import setup_logging, get_logger
from src.data_loader import DataLoader
from src.validation import Validator
from src.calculator import MetricCalculator
from src.narrative import NarrativeEngine
from src.chart_builder import ChartBuilder
from src.ppt_generator import PPTGenerator
from src.utils import sanitize_filename

setup_logging(config.LOG_DIR, config.LOG_LEVEL)
log = get_logger("app")

st.set_page_config(
    page_title="HarvestBridge Report Generator",
    page_icon="🌾",
    layout="centered",
)

st.title("🌾 HarvestBridge Portfolio Report Generator")
st.caption("Alitheia Capital  ·  Agri-Fintech Portfolio Monitoring  ·  Confidential")
st.divider()

# ── template check ─────────────────────────────────────────────────────────
if not config.TEMPLATE_PATH.exists():
    st.error(
        f"**Template not found:** `{config.TEMPLATE_PATH}`\n\n"
        "Run the one-time setup first:\n"
        "```\npython scripts/create_template.py "
        "HarvestBridge_Q1_2026_Report.pptx "
        "templates/HarvestBridge_Template.pptx\n```"
    )
    st.stop()

# ── step 1: upload ─────────────────────────────────────────────────────────
st.subheader("Step 1 — Upload quarterly data workbook")
uploaded = st.file_uploader(
    "Upload the HarvestBridge Excel workbook (.xlsx)",
    type=["xlsx"],
    help="Must contain sheets: 'Financial Performance' and 'KPI Dashboard'.",
)

if not uploaded:
    st.info("Upload the Excel workbook to begin.")
    st.stop()

st.success(f"File received: **{uploaded.name}**")

# ── step 2: validate ───────────────────────────────────────────────────────
st.subheader("Step 2 — Validation")

with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
    tmp.write(uploaded.read())
    tmp_path = Path(tmp.name)

validator = Validator(
    fin_sheet=config.SHEET_FINANCIAL,
    kpi_sheet=config.SHEET_KPI,
    required_financial_metrics=config.REQUIRED_FINANCIAL_METRICS,
    required_kpi_metrics=config.REQUIRED_KPI_METRICS,
)

with st.spinner("Validating workbook…"):
    val_report = validator.validate(tmp_path)

errors   = val_report.errors()
warnings = val_report.warnings()

if errors:
    for e in errors:
        msg = f"**{e.category}:** {e.message}"
        if e.detail:
            msg += f"\n\n_{e.detail}_"
        st.error(msg)
    try:
        tmp_path.unlink(missing_ok=True)
    except PermissionError:
        pass
    # tmp_path.unlink(missing_ok=True)
    # st.stop()

if warnings:
    with st.expander(f"⚠️ {len(warnings)} warning(s) — click to review"):
        for w in warnings:
            st.warning(f"**{w.category}:** {w.message}")

st.success(f"✅ {val_report.summary()}")

# ── step 3: detect available quarters and let client choose ───────────────
st.subheader("Step 3 — Select reporting quarter")

with st.spinner("Detecting available quarters…"):
    loader = DataLoader()
    raw    = loader.load(tmp_path, config.SHEET_FINANCIAL, config.SHEET_KPI)

available_quarters = raw.quarter_cols.all_quarters

if not available_quarters:
    st.error("No completed quarters found in the workbook.")
    try:
        tmp_path.unlink(missing_ok=True)
    except PermissionError:
        pass
    # tmp_path.unlink(missing_ok=True)
    st.stop()

selected_quarter = st.selectbox(
    "Which quarter do you want to generate a report for?",
    options=list(reversed(available_quarters)),   # most recent first
    index=0,
    help="Only completed (non-projected) quarters are shown.",
)

selected_prior_quarter = None
selected_yoy_quarter = None
if selected_quarter:
    actual_qtrs = raw.quarter_cols.actual_quarters
    if selected_quarter in actual_qtrs:
        idx = actual_qtrs.index(selected_quarter)
        if idx > 0:
            selected_prior_quarter = actual_qtrs[idx - 1]

    import re
    match = re.search(r"Q(\d)\s+(\d{4})", selected_quarter)
    if match:
        yoy_candidate = f"Q{match.group(1)} {int(match.group(2)) - 1}"
        selected_yoy_quarter = yoy_candidate if yoy_candidate in actual_qtrs else None

st.info(
    f"Reporting quarter: **{selected_quarter}**  |  "
    # f"Prior quarter: **{raw.quarter_cols.prior_quarter or 'N/A'}**  |  "
    # f"YoY comparison: **"
    # + (
    #     # Compute what the YoY quarter would be for the selection
    #     f"Q{selected_quarter[1]} {int(selected_quarter[-4:]) - 1}"
    #     if selected_quarter and len(selected_quarter) >= 7
    #     else "N/A"
    # )
    # + "**"
    f"Prior quarter: **{selected_prior_quarter or 'N/A'}**  |  "
    f"YoY comparison: **{selected_yoy_quarter or 'N/A'}**"
)


# st.info(
#     f"Reporting quarter: **{report_data.report_quarter}**  |  "
#     f"Prior quarter: **{prior_quarter}**  |  "
#     f"YoY comparison: **{yoy_quarter}**"
# )

# prior_quarter = report_data.prior.quarter if report_data.prior else "N/A"
# yoy_quarter = report_data.yoy.quarter if report_data.yoy else "N/A"


# ── step 4: generate ───────────────────────────────────────────────────────

st.subheader("Step 4 — Generate report")

if st.button("🚀 Generate Investor Report", type="primary", use_container_width=True):

    progress = st.progress(0, text="Computing metrics…")

    try:
        # Calculate
        calc        = MetricCalculator(config.KPI_DISPLAY_CONFIG, config.COMPANY["investment_quarter"])
        report_data = calc.compute(raw, target_quarter=selected_quarter)   # ← pass selection here
        progress.progress(30, text="Writing narrative…")

        # Narrative
        engine    = NarrativeEngine(config.COMPANY)
        narrative = engine.generate(report_data)
        progress.progress(55, text="Rendering chart…")

        # Chart
        chart_builder = ChartBuilder(config.CHART_COLORS)
        chart_img     = chart_builder.build_main_chart(report_data)
        progress.progress(70, text="Building PowerPoint…")

        # PPT
        generator  = PPTGenerator(config.SHAPE_MAP, config.KPI_DISPLAY_CONFIG, config.PLACEHOLDER)
        pptx_bytes = generator.generate(config.TEMPLATE_PATH, report_data, narrative, chart_img)
        progress.progress(95, text="Finalising…")

        try:
            tmp_path.unlink(missing_ok=True)
        except PermissionError:
            pass
        # tmp_path.unlink(missing_ok=True)
        progress.progress(100, text="Done!")

        # Metrics summary
        st.divider()
        st.subheader(f"📊 Metrics Summary — {report_data.report_quarter}")

        c  = report_data.current
        kp = report_data.current_kpi

        col1, col2, col3, col4 = st.columns(4)
        col1.metric(
            "Revenue",
            f"${c.total_revenue/1000:.1f}M",
            f"{c.revenue_yoy*100:+.1f}% YoY" if c.revenue_yoy is not None else None,
        )
        col2.metric(
            "Gross Margin",
            f"{c.gross_margin*100:.1f}%",
            f"{c.gross_margin_delta_bps_yoy:+.0f} bps YoY" if c.gross_margin_delta_bps_yoy is not None else None,
        )
        col3.metric(
            "EBITDA",
            f"${c.ebitda:.0f}K",
            f"{c.ebitda_qoq*100:+.1f}% QoQ" if c.ebitda_qoq is not None else None,
        )
        col4.metric(
            "Net Income / (Loss)",
            f"${c.net_income:+.0f}K",
        )

        # KPI row
        kpi_cols = st.columns(3)
        if kp.loans_disbursed:
            kpi_cols[0].metric(
                "Loans Disbursed",
                f"{int(kp.loans_disbursed):,}",
                f"{kp.loans_qoq*100:+.0f}% QoQ" if kp.loans_qoq is not None else None,
            )
        if kp.saas_users:
            kpi_cols[1].metric(
                "SaaS Users",
                f"{kp.saas_users/1000:.1f}K",
                f"{kp.saas_qoq*100:+.0f}% QoQ" if kp.saas_qoq is not None else None,
            )
        if kp.fte_total:
            kpi_cols[2].metric("FTE Headcount", int(kp.fte_total))

        # Download
        st.divider()
        filename = f"HarvestBridge_{sanitize_filename(report_data.report_quarter)}_Report.pptx"
        st.download_button(
            label="⬇️ Download Investor Report (.pptx)",
            data=pptx_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
            type="primary",
        )

        log.info("Report delivered: %s", filename)

    except Exception as exc:
        progress.empty()
        log.exception("Report generation failed.")
        st.error(f"**Report generation failed:** {exc}")
        try:
            tmp_path.unlink(missing_ok=True)
        except PermissionError:
            pass
        # tmp_path.unlink(missing_ok=True)