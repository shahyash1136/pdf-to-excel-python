"""
config.py — Application-wide constants and configuration.

All hard-coded values live here so the rest of the codebase stays clean
and easy to adjust without hunting through multiple files.
"""

import os

# ─── Paths ────────────────────────────────────────────────────────────────────
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR  = os.path.join(BASE_DIR, "Output")
LOGS_DIR    = os.path.join(BASE_DIR, "Logs")
ASSETS_DIR  = os.path.join(BASE_DIR, "Assets")

# Ensure runtime folders exist
for _dir in (OUTPUT_DIR, LOGS_DIR, ASSETS_DIR):
    os.makedirs(_dir, exist_ok=True)

# ─── Application metadata ─────────────────────────────────────────────────────
APP_NAME    = "PDF → Excel Extractor"
APP_VERSION = "1.0.0"

# ─── UI ───────────────────────────────────────────────────────────────────────
DEFAULT_THEME        = "dark"          # "dark" | "light" | "system"
DEFAULT_COLOR_SCHEME = "blue"          # "blue" | "green" | "dark-blue"
WINDOW_MIN_WIDTH     = 780
WINDOW_MIN_HEIGHT    = 580
WINDOW_TITLE         = f"{APP_NAME}  v{APP_VERSION}"

# ─── PDF processing ───────────────────────────────────────────────────────────
# Minimum text characters on a page to consider it "digital" (not scanned)
DIGITAL_TEXT_THRESHOLD = 50

# DPI used when rasterising scanned pages for OCR
OCR_DPI = 300

# pdfplumber table extraction settings
PDFPLUMBER_TABLE_SETTINGS: dict = {
    "vertical_strategy":   "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance":      3,
    "join_tolerance":      3,
    "edge_min_length":     3,
    "min_words_vertical":  3,
    "min_words_horizontal": 1,
    "intersection_tolerance": 3,
}

# ─── Excel / worksheet naming ─────────────────────────────────────────────────
EXCEL_MAX_SHEET_NAME_LEN = 31          # Hard Excel limit
EXCEL_INVALID_CHARS      = r'\/:*?[]'  # Characters disallowed in sheet names

# ─── Logging ──────────────────────────────────────────────────────────────────
LOG_LEVEL      = "DEBUG"
LOG_MAX_BYTES  = 5 * 1024 * 1024      # 5 MB per log file
LOG_BACKUP_COUNT = 3

# ─── Threading ────────────────────────────────────────────────────────────────
# Number of worker threads for page processing (set to 1 to disable parallel)
WORKER_THREADS = 1
