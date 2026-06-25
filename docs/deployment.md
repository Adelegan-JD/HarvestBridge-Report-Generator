# Deployment Guide — HarvestBridge Report Generator

## Prerequisites

- Python 3.10 or later
- pip
- The original HarvestBridge quarterly report PPTX (for one-time template setup)

---

## Initial Setup (Both Options)

```bash
# 1. Clone the repository
git clone <repo-url>
cd harvestbridge-report-generator

# 2. Create virtual environment
python -m venv .venv
source .venv/bin/activate    # Windows: .venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Create the placeholder template (ONE TIME ONLY)
python scripts/create_template.py \
    "path/to/HarvestBridge_Q1_2026_Report.pptx" \
    "templates/HarvestBridge_Template.pptx"
```

---

## Option A — Streamlit Web Application

**Advantages**: No installation for end-users, browser-based, multi-user, easy updates.
**Disadvantages**: Requires a server, network access needed, slightly more setup.
**Security**: Deploy on VPN/intranet only. Add Streamlit authentication.

```bash
# Start the app
streamlit run app.py

# Or on a specific port
streamlit run app.py --server.port 8502
```

For persistent deployment (Linux server):

```bash
# Using systemd
[Unit]
Description=HarvestBridge Report Generator
After=network.target

[Service]
User=harvestbridge
WorkingDirectory=/opt/harvestbridge-report-generator
ExecStart=/opt/harvestbridge-report-generator/.venv/bin/streamlit run app.py
Restart=always

[Install]
WantedBy=multi-user.target
```

**`.streamlit/config.toml`** for security hardening:

```toml
[server]
enableCORS = false
enableXsrfProtection = true
maxUploadSize = 50
headless = true

[browser]
gatherUsageStats = false
```

---

## Option B — Standalone Executable (PyInstaller)

**Advantages**: No Python needed on end-user machine, single file distribution, fully offline.
**Disadvantages**: Larger file (~150MB), updates require redistribution, no multi-user.
**Security**: Code-sign the binary. Distribute via internal software management only.

```bash
# Install PyInstaller
pip install pyinstaller

# Build
pyinstaller --onefile --windowed \
    --add-data "templates:templates" \
    --add-data "assets:assets" \
    --name "HarvestBridge_Report_Generator" \
    app.py

# Output: dist/HarvestBridge_Report_Generator.exe (Windows)
#         dist/HarvestBridge_Report_Generator     (Linux/Mac)
```

> **Note**: The `templates/` folder (containing the PPTX template) must be bundled.
> The `outputs/` and `logs/` directories are created at runtime in the user's
> working directory.

---

## Running Tests

```bash
# Run all tests
pytest tests/ -v

# Run with coverage
pytest tests/ -v --cov=src --cov-report=term-missing

# Run a specific test file
pytest tests/test_calculations.py -v
```

---

## Adding a New Quarter

No code changes required. Simply:

1. Open `HarvestBridge_Data.xlsx`
2. Add a new column (e.g. `Q2 2026`) to the `Financial Performance` sheet
3. Add the same quarter column to the `KPI Dashboard` sheet
4. Fill in the data
5. Upload the updated file to the app

The system will automatically detect the new quarter and use it as the latest.
