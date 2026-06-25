"""
src/data_loader.py — Dynamic Excel workbook loader.

Reads the Financial Performance and KPI Dashboard sheets.
All quarter columns are detected by regex — no hardcoded row or column indices.
Adding new quarters to the Excel file requires zero code changes.
"""

from __future__ import annotations

import re
import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd

from src.logging_config import get_logger

log = get_logger("data_loader")

# ─── regex patterns ──────────────────────────────────────────────────────────
_QTR_START  = re.compile(r'^Q([1-4])\s+(20\d{2})', re.IGNORECASE)
_QTR_SEARCH = re.compile(r'Q([1-4])\s+(20\d{2})', re.IGNORECASE)
_PROJ_RE    = re.compile(r'proj', re.IGNORECASE)
_FY_RE      = re.compile(r'^FY\s*20\d{2}', re.IGNORECASE)


# ─────────────────────────────────────────────────────────────────────────────
# DATA STRUCTURES
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class QuarterColumns:
    """Metadata about the quarter columns found in the Financial sheet."""
    all_quarters:       List[str]               # Sorted: all detected quarters
    actual_quarters:    List[str]               # Non-projected only (sorted)
    projected_quarters: List[str]               # Projected only (sorted)
    latest_actual:      str                     # Most recent actual quarter
    prior_quarter:      Optional[str]           # Quarter before latest_actual
    yoy_quarter:        Optional[str]           # Same Q, prior year
    col_map:            Dict[str, str]          # clean_name → original_col_header
    is_projected:       Dict[str, bool]         # clean_name → bool


@dataclass
class RawData:
    """Container returned by DataLoader.load()."""
    df_financial: pd.DataFrame   # Index=metric names, Columns=quarter names
    df_kpi:       pd.DataFrame   # Columns: Category, KPI Metric, + quarter cols
    quarter_cols: QuarterColumns
    kpi_quarters: List[str]      # Quarter column names present in KPI sheet


# ─────────────────────────────────────────────────────────────────────────────
# LOADER
# ─────────────────────────────────────────────────────────────────────────────

class DataLoader:
    """
    Reads the HarvestBridge Excel workbook.

    Usage:
        loader = DataLoader()
        raw = loader.load(filepath, fin_sheet, kpi_sheet)
    """

    def load(
        self,
        filepath: str | Path,
        fin_sheet: str = "Financial Performance",
        kpi_sheet: str = "KPI Dashboard",
    ) -> RawData:
        """
        Load both sheets from the workbook.

        Args:
            filepath:  Path to the .xlsx file.
            fin_sheet: Name of the financial performance sheet.
            kpi_sheet: Name of the KPI dashboard sheet.

        Returns:
            RawData containing both DataFrames and quarter metadata.

        Raises:
            ValueError: If sheets are missing or headers cannot be detected.
            FileNotFoundError: If the file does not exist.
        """
        path = Path(filepath)
        if not path.exists():
            raise FileNotFoundError(f"Workbook not found: {path}")

        log.info("Loading workbook: %s", path.name)

        # ── verify sheets exist ───────────────────────────────────────────────
        # xf = pd.ExcelFile(path)
        # available = xf.sheet_names
        
        with pd.ExcelFile(path, engine="openpyxl") as xf:
            available = xf.sheet_names

        for sheet in (fin_sheet, kpi_sheet):
            if sheet not in available:
                raise ValueError(
                    f"Sheet '{sheet}' not found. Available sheets: {available}"
                )

        # ── load financial sheet ──────────────────────────────────────────────
        df_fin, quarter_cols = self._load_financial(path, fin_sheet)

        # ── load KPI sheet ────────────────────────────────────────────────────
        df_kpi, kpi_quarters = self._load_kpi(path, kpi_sheet)

        log.info(
            "Loaded %d financial metrics | quarters: %s | latest actual: %s",
            len(df_fin),
            quarter_cols.all_quarters,
            quarter_cols.latest_actual,
        )

        return RawData(
            df_financial=df_fin,
            df_kpi=df_kpi,
            quarter_cols=quarter_cols,
            kpi_quarters=kpi_quarters,
        )

    # ─── financial sheet ──────────────────────────────────────────────────────

    def _load_financial(
        self, path: Path, sheet_name: str
    ) -> Tuple[pd.DataFrame, QuarterColumns]:
        """Load and normalise the Financial Performance sheet."""
        header_row = self._detect_fin_header_row(path, sheet_name)
        log.debug("Financial header row detected at row %d", header_row)

        df = pd.read_excel(
            path,
            sheet_name=sheet_name,
            header=header_row,
            index_col=0,
            engine="openpyxl",
        )

        # Strip whitespace from the metric-name index
        df.index = df.index.astype(str).str.strip()

        # Drop rows with all-NaN values (blank separator rows)
        df = df.dropna(how="all")

        # Build quarter column metadata
        quarter_cols = self._parse_quarter_columns(df.columns.tolist())

        # Keep only the recognised quarter columns (drop FY, variance cols, etc.)
        keep_cols = list(quarter_cols.col_map.values())
        df = df[[c for c in df.columns if c in keep_cols]]

        # Rename columns to clean quarter names
        reverse_map = {v: k for k, v in quarter_cols.col_map.items()}
        df = df.rename(columns=reverse_map)

        # Convert all values to numeric (coerce non-numeric to NaN)
        df = df.apply(pd.to_numeric, errors="coerce")

        return df, quarter_cols

    def _detect_fin_header_row(self, path: Path, sheet_name: str) -> int:
        """Find the row index (0-based) containing quarter column headers."""
        df_raw = pd.read_excel(
            path, sheet_name=sheet_name, header=None, engine="openpyxl"
        )
        for i, row in df_raw.iterrows():
            for val in row:
                if val and _QTR_START.match(str(val).strip()):
                    log.debug("Quarter header found in raw row %d", i)
                    return int(i)
        raise ValueError(
            f"Cannot detect quarter header row in sheet '{sheet_name}'. "
            "Ensure columns contain 'Q1 2025', 'Q2 2025', etc."
        )

    def _parse_quarter_columns(self, columns: list) -> QuarterColumns:
        """
        Parse a list of column headers and extract quarter metadata.

        Handles:
          - 'Q1 2025'
          - 'Q2 2026  (Proj.)'
          - 'Q2 2026 →'
          - Ignores 'FY 2025', 'vs Q2 2025'
        """
        col_map: Dict[str, str]   = {}
        is_proj: Dict[str, bool]  = {}

        for col in columns:
            col_str = str(col).strip()
            if _FY_RE.match(col_str):
                continue                         # skip FY annual columns

            m = _QTR_START.match(col_str)
            if not m:
                continue                         # skip non-quarter columns

            clean = f"Q{m.group(1)} {m.group(2)}"
            col_map[clean]  = col
            is_proj[clean]  = bool(_PROJ_RE.search(col_str))

        if not col_map:
            raise ValueError(
                "No quarter columns detected. Expected format: 'Q1 2025', 'Q2 2026', etc."
            )

        sorted_qtrs = _sort_quarters(list(col_map.keys()))
        actual      = [q for q in sorted_qtrs if not is_proj[q]]
        projected   = [q for q in sorted_qtrs if is_proj[q]]

        if not actual:
            # Fall back — treat all as actual (might be projected-only file)
            log.warning("No non-projected quarters found; treating all as actual.")
            actual = sorted_qtrs

        latest  = actual[-1]
        prior   = actual[-2] if len(actual) >= 2 else None
        yoy     = _find_yoy_quarter(latest, actual)

        return QuarterColumns(
            all_quarters=sorted_qtrs,
            actual_quarters=actual,
            projected_quarters=projected,
            latest_actual=latest,
            prior_quarter=prior,
            yoy_quarter=yoy,
            col_map=col_map,
            is_projected=is_proj,
        )

    # ─── KPI sheet ────────────────────────────────────────────────────────────

    def _load_kpi(
        self, path: Path, sheet_name: str
    ) -> Tuple[pd.DataFrame, List[str]]:
        """Load and normalise the KPI Dashboard sheet."""
        header_row = self._detect_kpi_header_row(path, sheet_name)
        log.debug("KPI header row detected at row %d", header_row)

        df = pd.read_excel(
            path,
            sheet_name=sheet_name,
            header=header_row,
            engine="openpyxl",
        )

        # Forward-fill the Category column (merged cells → NaN after first row)
        if len(df.columns) >= 1:
            df.iloc[:, 0] = df.iloc[:, 0].ffill()

        # Clean column names
        df.columns = [str(c).strip() for c in df.columns]

        # Drop completely empty rows
        df = df.dropna(how="all")

        # Detect which columns are quarters
        kpi_quarters: List[str] = []
        for col in df.columns:
            m = _QTR_SEARCH.search(str(col).strip())
            if m:
                clean = f"Q{m.group(1)} {m.group(2)}"
                if clean not in kpi_quarters:
                    kpi_quarters.append(clean)

        # Rename quarter columns to clean names
        rename_map: Dict[str, str] = {}
        seen: Dict[str, int] = {}
        for col in df.columns:
            m = _QTR_SEARCH.search(str(col).strip())
            if m:
                clean = f"Q{m.group(1)} {m.group(2)}"
                if clean not in seen:
                    rename_map[col] = clean
                    seen[clean] = 1
        df = df.rename(columns=rename_map)

        kpi_quarters = _sort_quarters(kpi_quarters)
        log.debug("KPI quarters: %s", kpi_quarters)
        return df, kpi_quarters

    def _detect_kpi_header_row(self, path: Path, sheet_name: str) -> int:
        """Find the header row in the KPI sheet by locating 'KPI Metric'."""
        df_raw = pd.read_excel(
            path, sheet_name=sheet_name, header=None, engine="openpyxl"
        )
        for i, row in df_raw.iterrows():
            for val in row:
                if val and "KPI Metric" in str(val):
                    log.debug("KPI header found in raw row %d", i)
                    return int(i)
        raise ValueError(
            f"Cannot detect KPI header row in sheet '{sheet_name}'. "
            "Ensure a row contains 'KPI Metric'."
        )


# ─────────────────────────────────────────────────────────────────────────────
# METRIC LOOKUP HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def find_fin_metric(df: pd.DataFrame, metric_name: str) -> Optional[str]:
    """
    Find the index label matching metric_name in the financial DataFrame.
    Case-insensitive, whitespace-stripped.
    Falls back to substring match if exact match fails.

    Returns the actual index label, or None if not found.
    """
    target = metric_name.strip().lower()
    # Exact match
    for idx in df.index:
        if str(idx).strip().lower() == target:
            return idx
    # Substring match (for partial names)
    for idx in df.index:
        if target in str(idx).strip().lower():
            return idx
    log.debug("Metric not found: '%s'", metric_name)
    return None


def get_fin_value(
    df: pd.DataFrame, metric_name: str, quarter: str
) -> Optional[float]:
    """
    Retrieve a single financial metric value for a given quarter.

    Returns None if metric or quarter not found.
    """
    row = find_fin_metric(df, metric_name)
    if row is None:
        return None
    if quarter not in df.columns:
        log.debug("Quarter '%s' not in financial columns: %s", quarter, df.columns.tolist())
        return None
    val = df.loc[row, quarter]
    if pd.isna(val):
        return None
    return float(val)


def find_kpi_metric(
    df_kpi: pd.DataFrame, metric_name: str, metric_col_idx: int = 1
) -> Optional[int]:
    """
    Find the row index in df_kpi where column metric_col_idx matches metric_name.
    Returns the integer iloc row index, or None.
    """
    if metric_col_idx >= len(df_kpi.columns):
        return None
    target = metric_name.strip().lower()
    col = df_kpi.iloc[:, metric_col_idx].astype(str).str.strip().str.lower()
    # Exact match
    matches = col == target
    if matches.any():
        return int(matches.idxmax())
    # Substring match
    substr = col.str.contains(re.escape(target), na=False)
    if substr.any():
        return int(substr.idxmax())
    log.debug("KPI metric not found: '%s'", metric_name)
    return None


def get_kpi_value(
    df_kpi: pd.DataFrame, metric_name: str, quarter: str, metric_col_idx: int = 1
) -> Optional[float]:
    """
    Retrieve a KPI value for a given quarter from the KPI DataFrame.

    Values like '22 months' are parsed to extract the numeric part.
    Returns None if not found.
    """
    row_idx = find_kpi_metric(df_kpi, metric_name, metric_col_idx)
    if row_idx is None:
        return None
    if quarter not in df_kpi.columns:
        log.debug("KPI quarter '%s' not in columns: %s", quarter, df_kpi.columns.tolist())
        return None
    val = df_kpi.loc[row_idx, quarter]
    if pd.isna(val):
        return None
    # Extract numeric portion from strings like '22 months'
    val_str = str(val).strip()
    num_match = re.search(r'-?\d+(\.\d+)?', val_str)
    if num_match:
        return float(num_match.group())
    try:
        return float(val)
    except (ValueError, TypeError):
        log.debug("Cannot parse KPI value '%s' for metric '%s'", val, metric_name)
        return None


# ─────────────────────────────────────────────────────────────────────────────
# PRIVATE HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _sort_quarters(quarters: List[str]) -> List[str]:
    """Sort quarter labels chronologically."""
    def _key(q: str) -> Tuple[int, int]:
        m = _QTR_SEARCH.search(q)
        if m:
            return int(m.group(2)), int(m.group(1))
        return 9999, 0
    return sorted(quarters, key=_key)


def _find_yoy_quarter(latest: str, actual_quarters: List[str]) -> Optional[str]:
    """
    Return the same calendar quarter from the prior year.
    E.g. 'Q1 2026' → 'Q1 2025' (if present in actual_quarters).
    """
    m = _QTR_SEARCH.search(latest)
    if not m:
        return None
    q_num, year = m.group(1), int(m.group(2))
    target = f"Q{q_num} {year - 1}"
    return target if target in actual_quarters else None