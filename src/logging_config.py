"""
src/logging_config.py — Enterprise logging setup.

Provides rotating file + console logging with structured formatting.
"""

import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

_configured = False


def setup_logging(
    log_dir: Path,
    log_level: str = "INFO",
    max_bytes: int = 10 * 1024 * 1024,
    backup_count: int = 5,
) -> logging.Logger:
    """
    Configure application-wide logging.

    Creates two handlers:
      1. RotatingFileHandler → logs/harvestbridge.log
      2. StreamHandler       → stderr (console)

    Args:
        log_dir:      Directory where log files are written.
        log_level:    Logging level string (DEBUG, INFO, WARNING, ERROR).
        max_bytes:    Maximum size of each log file before rotation.
        backup_count: Number of rotated log files to keep.

    Returns:
        The root logger for the application.
    """
    global _configured
    if _configured:
        return logging.getLogger("harvestbridge")

    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / "harvestbridge.log"

    fmt = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    level = getattr(logging, log_level.upper(), logging.INFO)

    file_handler = RotatingFileHandler(
        filename=str(log_file),
        maxBytes=max_bytes,
        backupCount=backup_count,
        encoding="utf-8",
    )
    file_handler.setFormatter(fmt)
    file_handler.setLevel(level)

    console_handler = logging.StreamHandler(sys.stderr)
    console_handler.setFormatter(fmt)
    console_handler.setLevel(logging.WARNING)   # Only warnings+ to console

    root = logging.getLogger("harvestbridge")
    root.setLevel(level)
    root.handlers.clear()
    root.addHandler(file_handler)
    root.addHandler(console_handler)
    root.propagate = False

    _configured = True
    root.info("Logging initialised — log file: %s", log_file)
    return root


def get_logger(name: str) -> logging.Logger:
    """Return a child logger under the 'harvestbridge' namespace."""
    return logging.getLogger(f"harvestbridge.{name}")