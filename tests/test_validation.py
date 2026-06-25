"""
tests/test_validation.py — Tests for the validation engine.
"""

import pytest
import pandas as pd
from pathlib import Path
from unittest.mock import patch, MagicMock

from src.validation import Validator, Severity
from src.data_loader import DataLoader, RawData


REQUIRED_FIN = [
    "Total revenue", "Gross profit", "EBITDA",
    "Net income / (loss)", "Gross margin (%)", "EBITDA margin (%)",
]
REQUIRED_KPI = [
    "No. of loans disbursed to smallholder farmers",
    "Active SaaS platform users (farmers & agents)",
]


def make_validator():
    return Validator(
        fin_sheet="Financial Performance",
        kpi_sheet="KPI Dashboard",
        required_financial_metrics=REQUIRED_FIN,
        required_kpi_metrics=REQUIRED_KPI,
    )


class TestFileChecks:
    def test_missing_file_returns_error(self, tmp_path):
        v = make_validator()
        report = v.validate(tmp_path / "nonexistent.xlsx")
        assert not report.passed
        errors = report.errors()
        assert any("not found" in e.message.lower() for e in errors)

    def test_invalid_file_format_returns_error(self, tmp_path):
        bad_file = tmp_path / "bad.xlsx"
        bad_file.write_bytes(b"not an excel file")
        v = make_validator()
        report = v.validate(bad_file)
        assert not report.passed


class TestSheetChecks:
    def test_missing_sheet_returns_error(self, tmp_path, sample_df_financial):
        # Create Excel with only one sheet
        path = tmp_path / "test.xlsx"
        sample_df_financial.to_excel(path, sheet_name="Financial Performance")
        v = make_validator()
        report = v.validate(path)
        assert not report.passed
        assert any("KPI Dashboard" in e.message for e in report.errors())

    def test_both_sheets_present_passes_sheet_check(
        self, tmp_path, sample_df_financial, sample_df_kpi
    ):
        path = tmp_path / "test.xlsx"
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            # Write minimal valid-looking sheets
            pd.DataFrame({"Q1 2026": [1]}).to_excel(w, sheet_name="Financial Performance")
            pd.DataFrame({"KPI Metric": ["test"], "Q1 2026": [1]}).to_excel(w, sheet_name="KPI Dashboard")
        # Sheet presence check should pass even if structure is minimal
        v = make_validator()
        report = v.validate(path)
        sheet_errors = [e for e in report.errors() if "Sheet" in e.category and "missing" in e.message]
        assert len(sheet_errors) == 0


class TestFinancialMetricChecks:
    def test_all_required_metrics_present(
        self, sample_df_financial, sample_quarter_cols, sample_df_kpi
    ):
        from src.data_loader import find_fin_metric
        for metric in REQUIRED_FIN:
            assert find_fin_metric(sample_df_financial, metric) is not None, \
                f"Metric '{metric}' not found in fixture"

    def test_missing_metric_found(self, sample_df_financial):
        from src.data_loader import find_fin_metric
        assert find_fin_metric(sample_df_financial, "Nonexistent metric XYZ") is None

    def test_case_insensitive_lookup(self, sample_df_financial):
        from src.data_loader import find_fin_metric
        assert find_fin_metric(sample_df_financial, "total revenue") is not None
        assert find_fin_metric(sample_df_financial, "TOTAL REVENUE") is not None


class TestFinancialReconciliation:
    def test_gross_profit_reconciles(self, sample_df_financial):
        """Gross Profit should equal Revenue - COGS within 1%."""
        from src.data_loader import get_fin_value
        q = "Q1 2026"
        rev  = get_fin_value(sample_df_financial, "Total revenue", q)
        cogs = get_fin_value(sample_df_financial, "Total cost of sales", q)
        gp   = get_fin_value(sample_df_financial, "Gross profit", q)
        assert abs((rev - cogs) - gp) < rev * 0.01

    def test_mismatched_gross_profit_detected(self, sample_df_financial):
        """Introduce a deliberate error and check it's caught."""
        bad_df = sample_df_financial.copy()
        bad_df.loc["Gross profit", "Q1 2026"] = 9999  # Wrong value
        from src.data_loader import get_fin_value
        rev  = get_fin_value(bad_df, "Total revenue", "Q1 2026")
        cogs = get_fin_value(bad_df, "Total cost of sales", "Q1 2026")
        gp   = get_fin_value(bad_df, "Gross profit", "Q1 2026")
        computed = rev - cogs
        diff = abs(gp - computed)
        assert diff > rev * 0.01  # Should exceed tolerance


class TestKPIChecks:
    def test_required_kpi_found(self, sample_df_kpi):
        from src.data_loader import find_kpi_metric
        for metric in REQUIRED_KPI:
            assert find_kpi_metric(sample_df_kpi, metric, 1) is not None

    def test_missing_kpi_returns_none(self, sample_df_kpi):
        from src.data_loader import find_kpi_metric
        assert find_kpi_metric(sample_df_kpi, "Nonexistent KPI ZZZ", 1) is None