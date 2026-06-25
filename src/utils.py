"""
src/utils.py — Shared utility functions.

Number formatting, safe arithmetic, and file helpers used across modules.
"""

import re
import math
import tempfile
import os
from pathlib import Path
from typing import Optional, Union


# ─────────────────────────────────────────────────────────────────────────────
# SAFE ARITHMETIC
# ─────────────────────────────────────────────────────────────────────────────

def safe_divide(numerator: float, denominator: float, default: float = 0.0) -> float:
    """Return numerator / denominator, or default when denominator is zero/None."""
    if denominator is None or denominator == 0 or math.isnan(denominator):
        return default
    if numerator is None or math.isnan(numerator):
        return default
    return numerator / denominator


def pct_change(current: float, prior: Optional[float]) -> Optional[float]:
    """
    Return percentage change as a fraction (0.15 = 15%).
    Returns None when prior is None, zero, or NaN.
    """
    if prior is None or prior == 0 or math.isnan(prior):
        return None
    return (current - prior) / abs(prior)


def bps_change(current_fraction: float, prior_fraction: Optional[float]) -> Optional[float]:
    """
    Return change in basis points between two margin fractions.
    E.g. (0.573, 0.509) → 640 bps
    Returns None when prior is None.
    """
    if prior_fraction is None:
        return None
    return (current_fraction - prior_fraction) * 10_000


def ppt_change(current_fraction: float, prior_fraction: Optional[float]) -> Optional[float]:
    """
    Return change in percentage points between two fractions.
    E.g. (0.573, 0.509) → 6.4 ppt
    """
    if prior_fraction is None:
        return None
    return (current_fraction - prior_fraction) * 100


# ─────────────────────────────────────────────────────────────────────────────
# NUMBER FORMATTING
# ─────────────────────────────────────────────────────────────────────────────

def fmt_usd_m(value_thousands: float, decimals: int = 1) -> str:
    """
    Format a value (in USD thousands) as a USD millions string.
    E.g. 3820 → '$3.8M'
    """
    millions = value_thousands / 1_000
    return f"${millions:,.{decimals}f}M"


def fmt_usd_k(value_thousands: float, decimals: int = 0) -> str:
    """
    Format a value (already in USD thousands) as a USD K string.
    E.g. 935 → 'USD 935K'
    """
    return f"USD {value_thousands:,.{decimals}f}K"


def fmt_integer_comma(value: float) -> str:
    """Format as a comma-separated integer. E.g. 44200 → '44,200'."""
    return f"{int(round(value)):,}"


def fmt_integer_k(value: float) -> str:
    """Format in thousands. E.g. 68400 → '68.4K'."""
    k = value / 1_000
    if k >= 100:
        return f"{k:.0f}K"
    return f"{k:.1f}K"


def fmt_percent(value_fraction: float, decimals: int = 1, sign: bool = False) -> str:
    """
    Format a fraction as a percentage string.
    E.g. (0.573) → '57.3%'
         (0.15, sign=True) → '+15.0%'
    """
    pct = value_fraction * 100
    prefix = "+" if sign and pct > 0 else ""
    return f"{prefix}{pct:.{decimals}f}%"


def fmt_pct_display(value_fraction: float) -> str:
    """Format for KPI table display: '57%' (no decimal if integer-ish)."""
    pct = value_fraction * 100
    if pct == int(pct):
        return f"{int(pct)}%"
    return f"{pct:.0f}%"


def fmt_growth_sign(value_fraction: Optional[float], decimals: int = 0) -> str:
    """
    Format a growth rate with a sign prefix for display in KPI table.
    E.g. 0.15 → '+15%', -0.05 → '-5%', None → 'N/A'
    """
    if value_fraction is None:
        return "N/A"
    pct = value_fraction * 100
    sign = "+" if pct >= 0 else ""
    return f"{sign}{pct:.{decimals}f}%"


def fmt_kpi(value: float, format_type: str) -> str:
    """
    Format a KPI value for display according to format_type.

    Args:
        value: The numeric value.
        format_type: One of 'integer_comma', 'integer_k', 'usd_m', 'percent'.
    """
    fmt_map = {
        "integer_comma": fmt_integer_comma,
        "integer_k":     fmt_integer_k,
        "usd_m":         lambda v: fmt_usd_m(v, decimals=1),
        "percent":       fmt_pct_display,
    }
    fn = fmt_map.get(format_type)
    if fn is None:
        return str(value)
    return fn(value)


# ─────────────────────────────────────────────────────────────────────────────
# STRING HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def sanitize_filename(s: str) -> str:
    """Remove characters unsafe for filenames."""
    return re.sub(r'[^\w\s\-]', '', s).strip().replace(' ', '_')


def updown(value: Optional[float], word_up: str = "up", word_down: str = "down") -> str:
    """Return 'up' or 'down' depending on the sign of value."""
    if value is None:
        return ""
    return word_up if value >= 0 else word_down


def improved_declined(value: Optional[float]) -> str:
    """Return 'improved' or 'declined'."""
    if value is None:
        return "changed"
    return "improved" if value >= 0 else "declined"


def rose_fell(value: Optional[float]) -> str:
    """Return 'rose' or 'fell'."""
    if value is None:
        return "moved"
    return "rose" if value >= 0 else "fell"


def profit_or_loss(net_income: float) -> tuple:
    """
    Return (label, abs_value_k) tuple describing net income/loss.
    E.g. (417.0) → ('net income', 417.0)
    E.g. (-198.0) → ('net loss', 198.0)
    """
    if net_income >= 0:
        return "net income", net_income
    return "net loss", abs(net_income)


def abs_delta(current: float, prior: Optional[float]) -> Optional[float]:
    """Return absolute change (current - prior)."""
    if prior is None:
        return None
    return current - prior


# ─────────────────────────────────────────────────────────────────────────────
# FILE HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def make_temp_file(suffix: str = ".tmp") -> Path:
    """Create a temporary file and return its path. Caller must delete it."""
    fd, path = tempfile.mkstemp(suffix=suffix)
    os.close(fd)
    return Path(path)


def delete_file_safely(path: Union[str, Path]) -> None:
    """Delete a file silently — no error if it doesn't exist."""
    try:
        Path(path).unlink()
    except FileNotFoundError:
        pass


def ensure_dir(directory: Union[str, Path]) -> Path:
    """Create directory (and parents) if it doesn't exist. Return Path."""
    p = Path(directory)
    p.mkdir(parents=True, exist_ok=True)
    return p