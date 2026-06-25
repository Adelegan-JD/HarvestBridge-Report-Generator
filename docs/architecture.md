# Architecture Documentation — HarvestBridge Report Generator

## System Overview

A modular Python application that transforms quarterly portfolio company data into investor-ready PowerPoint reports in under 10 seconds.


Excel Workbook

│

▼

┌─────────────┐

│ data_loader │  Dynamic header detection, metric lookup, quarter parsing

└──────┬──────┘

│ RawData

▼

┌─────────────┐

│  validation │  Pre-flight checks — sheets, metrics, reconciliation, KPI types

└──────┬──────┘

│ ValidationReport

▼

┌─────────────┐

│  calculator │  All growth rates, margins, KPI deltas → ReportData

└──────┬──────┘

├──────────────────────────────────────┐

▼                                      ▼

┌─────────────┐                     ┌──────────────┐

│  narrative  │                     │ chart_builder│

│  engine     │                     │ (matplotlib) │

└──────┬──────┘                     └──────┬───────┘

│ NarrativeContent                  │ BytesIO PNG

└──────────────┬────────────────────┘

▼

┌───────────────┐

│ ppt_generator │  Token replacement + chart injection

└───────┬───────┘

│ bytes (PPTX)

▼

Streamlit Download

```

## Module Responsibilities

| Module | Responsibility |
|---|---|
| `config.py` | All runtime constants — paths, sheet names, shape map, KPI config |
| `src/data_loader.py` | Dynamic Excel reading; detects quarters by regex, not hardcoded positions |
| `src/validation.py` | 10-point validation suite; user-friendly error messages for Streamlit |
| `src/calculator.py` | Extracts raw values, computes growth rates, produces `ReportData` |
| `src/narrative.py` | Template-based investor text generation; no hardcoded numbers |
| `src/chart_builder.py` | Matplotlib chart sized exactly to the PPTX placeholder (5.849" × 1.920") |
| `src/ppt_generator.py` | Token replacement in PPTX text frames; XML-level multi-paragraph handling |
| `scripts/create_template.py` | One-time tool to convert a real PPTX into a placeholder template |
| `app.py` | Streamlit UI — upload, validate, generate, download |

## Key Design Decisions

### Dynamic Quarter Detection
Quarter columns are detected by regex (`Q[1-4] 20XX`). Adding Q3 2026, Q4 2026,
or any future quarter to Excel requires zero code changes.

### Metric Lookup
Row labels are looked up by case-insensitive string matching, not row index.
`find_fin_metric("Total revenue")` returns the correct row regardless of row position.

### Text Replacement Strategy
The PPT generator uses a two-pass strategy:
1. **Token-only frames**: If a text frame contains *only* `{{TOKEN}}`, the entire
   frame is rebuilt with proper multi-paragraph XML, preserving the original run
   formatting (font size, colour, bold) from the first run.
2. **Inline tokens**: If `{{TOKEN}}` appears within longer text, it is replaced
   in-run without rebuilding the frame.

### Formatting Preservation
The template PPTX carries all visual design. Run properties (`<a:rPr>`) and
paragraph properties (`<a:pPr>`) are captured from the first run of each text
frame and deep-copied onto all replacement content.

### Memory-Only Processing
Uploaded Excel files are written to a `tempfile.NamedTemporaryFile` for pandas
compatibility, then immediately deleted after processing. The PPTX is generated
as `bytes` in memory and returned directly to Streamlit's download widget.
No user data persists to disk beyond the session.

## Data Flow Types
```

DataLoader.load()      → RawData(df_financial, df_kpi, quarter_cols, kpi_quarters)

MetricCalculator       → ReportData(current, prior, yoy, all_financials, all_kpi)

NarrativeEngine        → NarrativeContent(quarterly_update, valuation_update, outlook, footer)

ChartBuilder           → BytesIO (PNG)

PPTGenerator.generate()→ bytes (PPTX)
