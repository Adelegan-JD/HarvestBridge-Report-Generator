# HarvestBridge Portfolio Monitoring Tool

Automated quarterly investor report generator for Alitheia Capital.

This Streamlit app reads HarvestBridge financial and KPI Excel workbooks, validates the data, computes quarterly metrics, builds a chart, generates an investor narrative, and exports a PowerPoint report.

---

## Quick Start

1. Create and activate a virtual environment:

   Windows PowerShell:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

   macOS / Linux:
   ```bash
   python -m venv .venv
   source .venv/bin/activate
   ```

2. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

3. Create the template (one-time step):

   ```bash
   python scripts/create_template.py HarvestBridge_Q1_2026_Report.pptx templates/HarvestBridge_Template.pptx
   ```

4. Run the app:

   ```bash
   streamlit run app.py
   ```

5. In the browser:
   - Upload the HarvestBridge Excel workbook
   - Review validation warnings/errors
   - Select the reporting quarter
   - Click `Generate Investor Report`

---

## What this project does

- Validates Financial Performance and KPI Dashboard sheets
- Detects completed and projected quarter columns
- Computes QoQ and YoY metrics
- Generates an investor narrative
- Renders a chart from the selected quarter data
- Populates a PowerPoint template with computed values

---

## Repository structure

```text
First_Trial/
├── app.py
├── config.py
├── requirements.txt
├── scripts/
│   └── create_template.py
├── templates/
│   └── HarvestBridge_Template.pptx
├── src/
│   ├── calculator.py
│   ├── chart_builder.py
│   ├── data_loader.py
│   ├── logging_config.py
│   ├── narrative.py
│   ├── ppt_generator.py
│   ├── validation.py
│   └── utils.py
├── tests/
├── docs/
├── outputs/
│   └── reports/
└── logs/
```

---

## Deployment notes

- This project is designed for Streamlit deployment.
- For non-technical users, host it on Streamlit Cloud or an internal server and share the URL.
- Keep the `templates/HarvestBridge_Template.pptx` file present in the repository.

---

## Security and privacy

- No external APIs are called
- No cloud storage is used by the app itself
- No database is required
- Uploaded Excel files are processed locally and deleted after use
- Generated reports should not be committed to Git

---

## Running tests

```bash
pytest tests/ -v
```

---

## Useful links

- Architecture: `docs/architecture.md`
- Deployment: `docs/deployment.md`
- Security: `docs/security.md`

---

## Notes

If you add client data or generated report files locally, keep them outside source control. The repository already ignores common local artifacts such as `.venv/`, `*.xlsx`, `outputs/reports/*.pptx`, and `logs/*.log`.
