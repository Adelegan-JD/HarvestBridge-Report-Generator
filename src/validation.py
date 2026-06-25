"""
src/validation.py — Validation engine.

Runs pre-flight checks on the uploaded workbook before report generation.
All errors are user-friendly and displayed in Streamlit.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import List, Optional

import pandas as pd

from src.data_loader import (
    DataLoader, RawData,
    find_fin_metric, find_kpi_metric, get_fin_value,
)
from src.logging_config import get_logger

log = get_logger("validation")


class Severity(str, Enum):
    ERROR   = "error"
    WARNING = "warning"
    INFO    = "info"


@dataclass
class ValidationResult:
    severity: Severity
    category: str
    message:  str
    detail:   Optional[str] = None

    @property
    def is_error(self) -> bool:
        return self.severity == Severity.ERROR

    @property
    def is_warning(self) -> bool:
        return self.severity == Severity.WARNING

    def __str__(self) -> str:
        parts = [f"[{self.severity.upper()}] {self.category}: {self.message}"]
        if self.detail:
            parts.append(f"  ↳ {self.detail}")
        return "\n".join(parts)


@dataclass
class ValidationReport:
    results:     List[ValidationResult] = field(default_factory=list)
    passed:      bool = True

    def add(self, result: ValidationResult) -> None:
        self.results.append(result)
        if result.is_error:
            self.passed = False

    def errors(self) -> List[ValidationResult]:
        return [r for r in self.results if r.is_error]

    def warnings(self) -> List[ValidationResult]:
        return [r for r in self.results if r.is_warning]

    def infos(self) -> List[ValidationResult]:
        return [r for r in self.results if r.severity == Severity.INFO]

    def summary(self) -> str:
        e = len(self.errors())
        w = len(self.warnings())
        if self.passed:
            return f"✅ Validation passed — {w} warning(s)"
        return f"❌ Validation failed — {e} error(s), {w} warning(s)"


class Validator:
    """
    Runs a suite of validation checks on the uploaded workbook.

    Usage:
        report = Validator(fin_sheet, kpi_sheet, required_fin, required_kpi).validate(path)
    """

    def __init__(
        self,
        fin_sheet: str,
        kpi_sheet: str,
        required_financial_metrics: List[str],
        required_kpi_metrics: List[str],
    ):
        self.fin_sheet  = fin_sheet
        self.kpi_sheet  = kpi_sheet
        self.req_fin    = required_financial_metrics
        self.req_kpi    = required_kpi_metrics
        self._loader    = DataLoader()

    def validate(self, filepath: str | Path) -> ValidationReport:
        """
        Run all validation checks in sequence.

        Returns a ValidationReport. If any error-level check fails, the report
        is marked as not passed and subsequent checks that depend on the data
        are skipped gracefully.
        """
        vr = ValidationReport()
        path = Path(filepath)

        # 1. File exists
        if not self._check_file_exists(path, vr):
            return vr

        # 2. Readable as Excel
        xf = self._check_readable_excel(path, vr)
        if xf is None:
            return vr

        # 3. Required sheets present
        if not self._check_sheets(xf, vr):
            return vr

        # 4. Load data — header detection
        raw = self._load_data(path, vr)
        if raw is None:
            return vr

        # 5. At least one actual quarter
        self._check_min_quarters(raw, vr)

        # 6. Required financial metrics present
        self._check_required_financial_metrics(raw.df_financial, vr)

        # 7. Required KPI metrics present
        self._check_required_kpi_metrics(raw.df_kpi, vr)

        # 8. No missing values in latest actual quarter
        self._check_missing_values(raw, vr)

        # 9. Financial reconciliation (Gross Profit = Revenue - COGS)
        self._check_financial_reconciliation(raw, vr)

        # 10. KPI values are numeric (for detected quarter columns)
        self._check_kpi_numeric(raw, vr)

        # 11. Quarter naming consistency
        self._check_quarter_naming_consistency(raw, vr)

        log.info("Validation complete: %s", vr.summary())
        return vr

    # ─── individual checks ────────────────────────────────────────────────────

    def _check_file_exists(self, path: Path, vr: ValidationReport) -> bool:
        if path.exists():
            vr.add(ValidationResult(Severity.INFO, "File", f"File accepted: {path.name}"))
            return True
        vr.add(ValidationResult(
            Severity.ERROR, "File",
            f"File not found: {path.name}",
            "Ensure the file path is correct and the file has not been moved.",
        ))
        return False

    def _check_readable_excel(
        self, path: Path, vr: ValidationReport
    ) -> Optional[pd.ExcelFile]:
        try:
            xf = pd.ExcelFile(path, engine="openpyxl")
            vr.add(ValidationResult(Severity.INFO, "File", "File is a valid Excel workbook."))
            return xf
        except Exception as exc:
            vr.add(ValidationResult(
                Severity.ERROR, "File",
                "Cannot read the file as an Excel workbook.",
                f"Error: {exc}. Ensure the file is a valid .xlsx file (not .xls or .csv).",
            ))
            return None

    def _check_sheets(self, xf: pd.ExcelFile, vr: ValidationReport) -> bool:
        ok = True
        for sheet in (self.fin_sheet, self.kpi_sheet):
            if sheet in xf.sheet_names:
                vr.add(ValidationResult(
                    Severity.INFO, "Sheets", f"Sheet '{sheet}' found."
                ))
            else:
                vr.add(ValidationResult(
                    Severity.ERROR, "Sheets",
                    f"Required sheet '{sheet}' is missing.",
                    f"Available sheets: {xf.sheet_names}. "
                    f"Rename the sheet to exactly '{sheet}'.",
                ))
                ok = False
        return ok

    def _load_data(
        self, path: Path, vr: ValidationReport
    ) -> Optional[RawData]:
        try:
            raw = self._loader.load(path, self.fin_sheet, self.kpi_sheet)
            vr.add(ValidationResult(
                Severity.INFO, "Structure",
                f"Quarter columns detected: {raw.quarter_cols.all_quarters}",
            ))
            return raw
        except ValueError as exc:
            vr.add(ValidationResult(
                Severity.ERROR, "Structure",
                str(exc),
                "Ensure the sheet has column headers like 'Q1 2025', 'Q2 2026', etc.",
            ))
            return None
        except Exception as exc:
            vr.add(ValidationResult(
                Severity.ERROR, "Structure",
                f"Unexpected error loading data: {exc}",
            ))
            return None

    def _check_min_quarters(self, raw: RawData, vr: ValidationReport) -> None:
        n = len(raw.quarter_cols.actual_quarters)
        if n >= 1:
            q = raw.quarter_cols.latest_actual
            vr.add(ValidationResult(
                Severity.INFO, "Quarters",
                f"Latest actual quarter: {q} ({n} actual quarter(s) found).",
            ))
        else:
            vr.add(ValidationResult(
                Severity.ERROR, "Quarters",
                "No actual (non-projected) quarters found in the workbook.",
                "Add at least one quarter column such as 'Q1 2026' with financial data.",
            ))

    def _check_required_financial_metrics(
        self, df_fin: pd.DataFrame, vr: ValidationReport
    ) -> None:
        for metric in self.req_fin:
            row = find_fin_metric(df_fin, metric)
            if row is not None:
                vr.add(ValidationResult(
                    Severity.INFO, "Financial Metrics",
                    f"'{metric}' — found.",
                ))
            else:
                vr.add(ValidationResult(
                    Severity.ERROR, "Financial Metrics",
                    f"Required metric '{metric}' not found in sheet '{self.fin_sheet}'.",
                    "Check the row label spelling. The lookup is case-insensitive.",
                ))

    def _check_required_kpi_metrics(
        self, df_kpi: pd.DataFrame, vr: ValidationReport
    ) -> None:
        for metric in self.req_kpi:
            row = find_kpi_metric(df_kpi, metric, metric_col_idx=1)
            if row is not None:
                vr.add(ValidationResult(
                    Severity.INFO, "KPI Metrics",
                    f"'{metric}' — found.",
                ))
            else:
                vr.add(ValidationResult(
                    Severity.WARNING, "KPI Metrics",
                    f"KPI metric '{metric}' not found.",
                    "This KPI will show as N/A in the report. "
                    "Check the KPI Dashboard sheet row labels.",
                ))

    def _check_missing_values(self, raw: RawData, vr: ValidationReport) -> None:
        latest = raw.quarter_cols.latest_actual
        if latest not in raw.df_financial.columns:
            return
        col = raw.df_financial[latest]
        # Check only rows that have labels (drop blank index rows)
        col_named = col[col.index.str.strip() != "nan"]
        missing = col_named[col_named.isna()]
        if missing.empty:
            vr.add(ValidationResult(
                Severity.INFO, "Missing Values",
                f"No missing values in the latest quarter ({latest}).",
            ))
        else:
            vr.add(ValidationResult(
                Severity.WARNING, "Missing Values",
                f"{len(missing)} cell(s) are empty in column '{latest}'.",
                f"Rows with missing data: {list(missing.index[:5])}",
            ))

    def _check_financial_reconciliation(
        self, raw: RawData, vr: ValidationReport
    ) -> None:
        """Verify Gross Profit = Revenue - Total COGS within 1%."""
        df = raw.df_financial
        latest = raw.quarter_cols.latest_actual
        if latest not in df.columns:
            return

        rev = get_fin_value(df, "Total revenue", latest)
        cogs = get_fin_value(df, "Total cost of sales", latest)
        gp_stated = get_fin_value(df, "Gross profit", latest)

        if None in (rev, cogs, gp_stated):
            vr.add(ValidationResult(
                Severity.WARNING, "Reconciliation",
                "Cannot verify Gross Profit reconciliation — one or more values missing.",
            ))
            return

        gp_computed = rev - cogs
        diff = abs(gp_stated - gp_computed)
        tolerance = abs(rev) * 0.01  # 1% of revenue

        if diff <= tolerance:
            vr.add(ValidationResult(
                Severity.INFO, "Reconciliation",
                f"Gross Profit reconciles: {rev:.0f} - {cogs:.0f} = {gp_computed:.0f} "
                f"(stated: {gp_stated:.0f}).",
            ))
        else:
            vr.add(ValidationResult(
                Severity.ERROR, "Reconciliation",
                f"Gross Profit does not reconcile for {latest}.",
                f"Revenue ({rev:.0f}) - COGS ({cogs:.0f}) = {gp_computed:.0f}, "
                f"but stated Gross Profit is {gp_stated:.0f} "
                f"(difference: {diff:.0f}, threshold: {tolerance:.0f}). "
                "Check for formula errors in the Excel workbook.",
            ))

    def _check_kpi_numeric(self, raw: RawData, vr: ValidationReport) -> None:
        """Check that KPI values for detected quarters are numeric."""
        df = raw.df_kpi
        non_numeric_count = 0

        for quarter in raw.kpi_quarters:
            if quarter not in df.columns:
                continue
            col = df[quarter]
            for val in col:
                if pd.isna(val):
                    continue
                val_str = str(val).strip()
                import re
                if not re.search(r'\d', val_str):
                    non_numeric_count += 1

        if non_numeric_count == 0:
            vr.add(ValidationResult(
                Severity.INFO, "KPI Numeric",
                "All KPI values contain numeric data.",
            ))
        else:
            vr.add(ValidationResult(
                Severity.WARNING, "KPI Numeric",
                f"{non_numeric_count} KPI cell(s) contain no numeric data.",
                "Some KPI values may render as 'N/A' in the report.",
            ))

    def _check_quarter_naming_consistency(
        self, raw: RawData, vr: ValidationReport
    ) -> None:
        """Warn if the KPI sheet has quarters not in the financial sheet."""
        fin_qtrs = set(raw.quarter_cols.all_quarters)
        kpi_qtrs = set(raw.kpi_quarters)
        kpi_only = kpi_qtrs - fin_qtrs
        fin_only = fin_qtrs - kpi_qtrs

        if not kpi_only and not fin_only:
            vr.add(ValidationResult(
                Severity.INFO, "Quarter Consistency",
                "Quarter columns are consistent across both sheets.",
            ))
        else:
            detail_parts = []
            if fin_only:
                detail_parts.append(f"Only in Financial: {sorted(fin_only)}")
            if kpi_only:
                detail_parts.append(f"Only in KPI: {sorted(kpi_only)}")
            vr.add(ValidationResult(
                Severity.WARNING, "Quarter Consistency",
                "Quarter columns differ between the Financial and KPI sheets.",
                " | ".join(detail_parts),
            ))