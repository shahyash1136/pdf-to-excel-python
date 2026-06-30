"""
excel_writer.py — Writes merged tables to an Excel workbook.

One :class:`MergedTable` → one worksheet.
Header row is styled (bold, background fill, auto-filter enabled).
Column widths are auto-fitted based on content.
"""

from __future__ import annotations

import os
from typing import List, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from config import OUTPUT_DIR
from table_merger import MergedTable
from utils import get_logger, pdf_to_xlsx_path

logger = get_logger(__name__)

# ─── Styling constants ────────────────────────────────────────────────────────
HEADER_FILL_COLOR  = "2F75B6"    # dark blue (hex, no #)
HEADER_FONT_COLOR  = "FFFFFF"    # white text
HEADER_FONT_BOLD   = True
MAX_COL_WIDTH      = 60          # characters — prevents absurdly wide columns
MIN_COL_WIDTH      = 8           # characters


# ─── ExcelWriter ─────────────────────────────────────────────────────────────

class ExcelWriter:
    """
    Writes a list of :class:`~table_merger.MergedTable` objects to a single
    ``.xlsx`` workbook.

    Args:
        pdf_path:   Path to the source PDF (used to derive the output filename).
        output_dir: Directory where the ``.xlsx`` will be saved.
                    Defaults to :data:`config.OUTPUT_DIR`.
    """

    def __init__(
        self,
        pdf_path: str,
        output_dir: Optional[str] = None,
    ) -> None:
        self._pdf_path   = pdf_path
        self._output_dir = output_dir or OUTPUT_DIR
        os.makedirs(self._output_dir, exist_ok=True)

    # ── Public API ────────────────────────────────────────────────────────────

    def write(self, merged_tables: List[MergedTable]) -> str:
        """
        Create the Excel workbook and populate it.

        Args:
            merged_tables: Ordered list of merged tables to write.

        Raises:
            ValueError:    If *merged_tables* is empty.
            PermissionError: If the output file is locked (e.g. open in Excel).
            OSError:       On other I/O failures.

        Returns:
            Absolute path to the saved ``.xlsx`` file.
        """
        if not merged_tables:
            raise ValueError("No tables to write — merged_tables is empty.")

        out_path = pdf_to_xlsx_path(self._pdf_path, self._output_dir)

        logger.info(
            "Creating workbook: %s  (%d sheet(s)).",
            out_path,
            len(merged_tables),
        )

        wb = openpyxl.Workbook()
        # Remove the default empty sheet
        wb.remove(wb.active)

        for mt in merged_tables:
            self._write_sheet(wb, mt)

        # ── Save ──────────────────────────────────────────────────────────────
        try:
            wb.save(out_path)
        except PermissionError as exc:
            raise PermissionError(
                f"Cannot save '{out_path}' — is the file open in Excel?"
            ) from exc
        except OSError as exc:
            raise OSError(f"Failed to write Excel file: {exc}") from exc

        logger.info("Workbook saved: %s", out_path)
        return out_path

    # ── Internal helpers ──────────────────────────────────────────────────────

    @staticmethod
    def _write_sheet(wb: openpyxl.Workbook, mt: MergedTable) -> None:
        """
        Add one worksheet for *mt* to the workbook.

        Args:
            wb: Open openpyxl workbook.
            mt: Merged table to write.
        """
        ws = wb.create_sheet(title=mt.sheet_name)

        headers = mt.headers
        df      = mt.dataframe

        # ── Header row (row 1) ─────────────────────────────────────────────
        header_fill = PatternFill(
            fill_type="solid",
            fgColor=HEADER_FILL_COLOR,
        )
        header_font = Font(
            bold=HEADER_FONT_BOLD,
            color=HEADER_FONT_COLOR,
        )

        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill   = header_fill
            cell.font   = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # ── Data rows ──────────────────────────────────────────────────────
        for row_idx, row in enumerate(df.itertuples(index=False), start=2):
            for col_idx, value in enumerate(row, start=1):
                cell_val = ExcelWriter._coerce_value(value)
                ws.cell(row=row_idx, column=col_idx, value=cell_val)

        # ── Auto-filter ────────────────────────────────────────────────────
        if headers:
            last_col = get_column_letter(len(headers))
            ws.auto_filter.ref = f"A1:{last_col}1"

        # ── Column widths ──────────────────────────────────────────────────
        ExcelWriter._autofit_columns(ws, headers, df)

        # ── Freeze the header row ──────────────────────────────────────────
        ws.freeze_panes = "A2"

        logger.debug(
            "Sheet '%s' — %d row(s) × %d col(s) written.",
            mt.sheet_name,
            len(df),
            len(headers),
        )

    @staticmethod
    def _coerce_value(value):
        """
        Convert a raw cell value to a type Excel can store natively.

        Tries integer → float → string in order.

        Args:
            value: Raw value from the DataFrame.

        Returns:
            int, float, or str.
        """
        if value is None or (isinstance(value, float) and value != value):
            # None or NaN → empty string
            return ""
        s = str(value).strip()
        if s == "":
            return ""
        # Try numeric coercion
        try:
            int_val = int(s)
            return int_val
        except (ValueError, TypeError):
            pass
        try:
            float_val = float(s.replace(",", ""))
            return float_val
        except (ValueError, TypeError):
            pass
        return s

    @staticmethod
    def _autofit_columns(ws, headers: list, df) -> None:
        """
        Set column widths based on the maximum content length.

        Args:
            ws:      openpyxl worksheet.
            headers: Column header strings.
            df:      DataFrame with data rows.
        """
        for col_idx, header in enumerate(headers, start=1):
            col_letter = get_column_letter(col_idx)
            max_len    = len(str(header))

            # Sample up to 1 000 rows to estimate width without being too slow
            sample_col = df.iloc[:1000, col_idx - 1].astype(str)
            if not sample_col.empty:
                max_len = max(max_len, sample_col.str.len().max())

            # Clamp to sane range and add a small padding
            width = max(MIN_COL_WIDTH, min(MAX_COL_WIDTH, max_len + 2))
            ws.column_dimensions[col_letter].width = width
