"""
utils.py — Shared utility functions used across the application.

Covers:
  • Logging initialisation
  • Worksheet-name sanitisation and deduplication
  • File-path helpers
  • Elapsed-time formatting
"""

from __future__ import annotations

import logging
import os
import re
import string
import time
from logging.handlers import RotatingFileHandler
from typing import List

from config import (
    EXCEL_INVALID_CHARS,
    EXCEL_MAX_SHEET_NAME_LEN,
    LOG_BACKUP_COUNT,
    LOG_LEVEL,
    LOG_MAX_BYTES,
    LOGS_DIR,
)


# ─── Logging ──────────────────────────────────────────────────────────────────

def get_logger(name: str) -> logging.Logger:
    """
    Return a logger that writes to both the console and a rotating file.

    Files land in ``Logs/<name>.log``.  Each module should call this once at
    the top level with ``__name__`` so log records can be traced back to their
    source.

    Args:
        name: Logger / module name.

    Returns:
        Configured :class:`logging.Logger` instance.
    """
    logger = logging.getLogger(name)
    if logger.handlers:
        # Already configured — avoid adding duplicate handlers on re-import
        return logger

    logger.setLevel(getattr(logging, LOG_LEVEL, logging.DEBUG))

    fmt = logging.Formatter(
        fmt="%(asctime)s [%(levelname)-8s] %(name)s — %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # Console handler
    ch = logging.StreamHandler()
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    # File handler (rotating)
    log_file = os.path.join(LOGS_DIR, f"{name.replace('.', '_')}.log")
    fh = RotatingFileHandler(
        log_file, maxBytes=LOG_MAX_BYTES, backupCount=LOG_BACKUP_COUNT, encoding="utf-8"
    )
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    return logger


# ─── Worksheet naming ─────────────────────────────────────────────────────────

def sanitise_sheet_name(raw: str) -> str:
    """
    Convert a raw string into a valid Excel worksheet name.

    Rules applied:
      • Replace invalid characters (``\\/:*?[]``) with ``_``
      • Collapse consecutive underscores / whitespace
      • Strip leading / trailing whitespace and underscores
      • Truncate to ``EXCEL_MAX_SHEET_NAME_LEN`` characters

    Args:
        raw: Unsanitised name candidate.

    Returns:
        Sanitised name safe for use as an Excel worksheet name.
    """
    # Replace Excel-invalid characters
    for ch in EXCEL_INVALID_CHARS:
        raw = raw.replace(ch, "_")

    # Replace whitespace with underscore
    raw = re.sub(r"\s+", "_", raw)

    # Collapse multiple underscores
    raw = re.sub(r"_{2,}", "_", raw)

    # Strip leading / trailing underscores and whitespace
    raw = raw.strip("_").strip()

    # Truncate
    raw = raw[:EXCEL_MAX_SHEET_NAME_LEN]

    # Fallback if result is empty
    return raw or "Sheet"


def build_sheet_name(headers: List[str]) -> str:
    """
    Derive a worksheet name from a list of column header strings.

    Joins the first few header words with underscores and truncates to stay
    within the Excel 31-character limit.

    Args:
        headers: Column header names for this table group.

    Returns:
        Sanitised, truncated worksheet name.
    """
    if not headers:
        return "Sheet"

    # Use all headers joined; sanitise each individually first
    parts: list[str] = []
    for h in headers:
        clean = sanitise_sheet_name(str(h)) if h else ""
        if clean:
            parts.append(clean)

    joined = "_".join(parts)
    return sanitise_sheet_name(joined)[:EXCEL_MAX_SHEET_NAME_LEN]


def unique_sheet_name(candidate: str, existing: set[str]) -> str:
    """
    Ensure *candidate* is unique among *existing* names.

    If it clashes, append ``_1``, ``_2``, … until a free slot is found.
    The result always fits within ``EXCEL_MAX_SHEET_NAME_LEN`` chars.

    Args:
        candidate: Preferred worksheet name.
        existing:  Set of names already in use.

    Returns:
        Unique worksheet name.
    """
    if candidate not in existing:
        return candidate

    suffix_width = 4   # room for "_999"
    base = candidate[: EXCEL_MAX_SHEET_NAME_LEN - suffix_width]
    counter = 1
    while True:
        new_name = f"{base}_{counter}"
        if new_name not in existing:
            return new_name
        counter += 1


# ─── File helpers ─────────────────────────────────────────────────────────────

def pdf_to_xlsx_path(pdf_path: str, output_dir: str) -> str:
    """
    Return the output ``.xlsx`` path for a given PDF path.

    Example::

        pdf_to_xlsx_path("/home/user/Invoice.pdf", "/out")
        # → "/out/Invoice.xlsx"

    Args:
        pdf_path:   Absolute or relative path to the source PDF.
        output_dir: Directory where the Excel file will be saved.

    Returns:
        Full path to the target ``.xlsx`` file.
    """
    basename = os.path.basename(pdf_path)
    stem, _ = os.path.splitext(basename)
    return os.path.join(output_dir, f"{stem}.xlsx")


# ─── Time helpers ─────────────────────────────────────────────────────────────

class Timer:
    """Simple wall-clock timer for measuring processing durations."""

    def __init__(self) -> None:
        self._start: float = time.perf_counter()

    def reset(self) -> None:
        """Restart the timer."""
        self._start = time.perf_counter()

    def elapsed(self) -> float:
        """Return seconds elapsed since creation / last reset."""
        return time.perf_counter() - self._start

    def elapsed_str(self) -> str:
        """
        Return a human-readable elapsed time string.

        Examples: ``"0.45 s"``, ``"12.3 s"``, ``"3 min 07 s"``
        """
        secs = self.elapsed()
        if secs < 60:
            return f"{secs:.1f} s"
        mins = int(secs // 60)
        rem  = int(secs % 60)
        return f"{mins} min {rem:02d} s"


def format_seconds(secs: float) -> str:
    """
    Format a duration in seconds into a concise human-readable string.

    Args:
        secs: Duration in seconds.

    Returns:
        Formatted string, e.g. ``"45.2 s"`` or ``"2 min 03 s"``.
    """
    if secs < 60:
        return f"{secs:.1f} s"
    mins = int(secs // 60)
    rem  = int(secs % 60)
    return f"{mins} min {rem:02d} s"
