"""
table_extractor.py — Table extraction from individual PDF pages.

Two strategies are implemented:
  • Digital extraction  — uses pdfplumber for precise table detection.
  • OCR extraction      — rasterises the page then uses img2table + Tesseract.

Both strategies return a list of :class:`RawTable` objects that the
:mod:`table_merger` module then groups and merges.
"""

from __future__ import annotations

import warnings
from dataclasses import dataclass, field
from typing import Callable, List, Optional

import pandas as pd
import pdfplumber

from config import OCR_DPI, PDFPLUMBER_TABLE_SETTINGS
from pdf_processor import PDFProcessor
from utils import get_logger

logger = get_logger(__name__)


# ─── Public data structures ───────────────────────────────────────────────────


@dataclass
class RawTable:
    """A single extracted table before merging or naming."""

    page_number: int  # 1-based source page
    table_index: int  # 0-based index within the page
    headers: List[str]  # column header names
    dataframe: pd.DataFrame  # rows only (headers already promoted)
    source: str = "digital"  # "digital" | "ocr"

    @property
    def header_key(self) -> tuple:
        """Hashable key representing the column signature."""
        return tuple(h.strip().lower() if h else "" for h in self.headers)

    def __repr__(self) -> str:
        return (
            f"RawTable(page={self.page_number}, idx={self.table_index}, "
            f"rows={len(self.dataframe)}, source={self.source!r})"
        )


# ─── TableExtractor ───────────────────────────────────────────────────────────


class TableExtractor:
    """
    Extracts tables page-by-page from a PDF using the appropriate strategy.

    Args:
        processor:       Opened :class:`~pdf_processor.PDFProcessor` instance.
        progress_cb:     Optional callback ``(page_num, total_pages) → None``
                         called after each page is processed.
        cancel_flag:     A mutable list ``[False]``; set ``cancel_flag[0] = True``
                         from another thread to abort extraction cleanly.
    """

    def __init__(
        self,
        processor: PDFProcessor,
        progress_cb: Optional[Callable[[int, int], None]] = None,
        cancel_flag: Optional[list] = None,
    ) -> None:
        self._proc = processor
        self._progress_cb = progress_cb
        self._cancel_flag = cancel_flag or [False]

    # ── Main entry point ──────────────────────────────────────────────────────

    def extract_all(self) -> List[RawTable]:
        """
        Iterate over every page and extract tables.

        Returns:
            Flat list of :class:`RawTable` objects in page/table order.
        """
        total = self._proc.get_total_pages()
        all_tables: List[RawTable] = []

        logger.info("Starting extraction — %d page(s).", total)

        plumber_pdf = self._proc.open_plumber()

        for page_num in range(1, total + 1):
            if self._cancel_flag[0]:
                logger.info("Extraction cancelled at page %d.", page_num)
                break

            page_result = self._proc.detect_page_type(page_num)

            if page_result.is_scanned:
                logger.info("Page %d → OCR path.", page_num)
                tables = self._extract_ocr(page_num)
            else:
                logger.info("Page %d → digital path.", page_num)
                tables = self._extract_digital(plumber_pdf, page_num)

            logger.info(
                "Page %d — %d table(s) found via %s.",
                page_num,
                len(tables),
                "OCR" if page_result.is_scanned else "digital",
            )
            all_tables.extend(tables)

            if self._progress_cb:
                self._progress_cb(page_num, total)

        logger.info("Extraction complete — %d table(s) total.", len(all_tables))
        return all_tables

    # ── Digital extraction ────────────────────────────────────────────────────

    def _extract_digital(
        self,
        plumber_pdf: pdfplumber.PDF,
        page_number: int,
    ) -> List[RawTable]:
        """
        Extract tables from a digitally generated page using pdfplumber.

        Tries line-based extraction first, then text-based, and picks the
        strategy that produces the most data overall.

        Args:
            plumber_pdf: Open pdfplumber PDF object.
            page_number: 1-based page index.

        Returns:
            List of :class:`RawTable` objects from this page.
        """
        idx = page_number - 1
        page = plumber_pdf.pages[idx]
        results: List[RawTable] = []

        # Strategy 1 — line-based settings (works for bordered tables)
        raw_tables_lines = self._plumber_extract(page, PDFPLUMBER_TABLE_SETTINGS)

        # Strategy 2 — text-based heuristics (works for borderless tables)
        fallback_settings = {
            "vertical_strategy": "text",
            "horizontal_strategy": "text",
        }
        raw_tables_text = self._plumber_extract(page, fallback_settings)

        # Pick the strategy that found more actual data rows
        raw_tables = self._pick_best_strategy(raw_tables_lines, raw_tables_text)

        for t_idx, raw in enumerate(raw_tables):
            rt = self._raw_to_rawtable(raw, page_number, t_idx, source="digital")
            if rt is not None:
                results.append(rt)

        return results

    @staticmethod
    def _pick_best_strategy(tables_lines: list, tables_text: list) -> list:
        """
        Compare two extraction strategies and return the one with more data.

        Counts the total number of data rows (excluding headers) across all
        tables for each strategy.

        Args:
            tables_lines: Tables from line-based strategy.
            tables_text: Tables from text-based strategy.

        Returns:
            The strategy results with more total data rows.
        """
        if not tables_lines and not tables_text:
            return []
        if not tables_lines:
            return tables_text
        if not tables_text:
            return tables_lines

        # Count data rows (assume first row is header)
        def count_data_rows(tables: list) -> int:
            total = 0
            for table in tables:
                if isinstance(table, list) and len(table) > 1:
                    total += len(table) - 1  # Subtract header row
            return total

        lines_count = count_data_rows(tables_lines)
        text_count = count_data_rows(tables_text)

        logger.debug(
            "Strategy comparison: lines=%d data rows, text=%d data rows.",
            lines_count,
            text_count,
        )

        return tables_text if text_count > lines_count else tables_lines

    @staticmethod
    def _plumber_extract(
        page: pdfplumber.page.Page,
        settings: dict,
    ) -> list:
        """
        Wrapper around pdfplumber's extract_tables with error guarding.

        Args:
            page:     pdfplumber page object.
            settings: Table extraction settings dict.

        Returns:
            List of raw table data (list-of-list-of-str) or empty list.
        """
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                tables = page.extract_tables(table_settings=settings)
            return tables or []
        except Exception as exc:
            logger.warning("pdfplumber extract_tables error: %s", exc)
            return []

    # ── OCR extraction ────────────────────────────────────────────────────────

    def _extract_ocr(self, page_number: int) -> List[RawTable]:
        """
        Extract tables from a scanned page via image → OCR → table detection.

        Requires ``pdf2image`` and ``img2table`` (with Tesseract backend).
        Falls back gracefully if either is unavailable.

        Args:
            page_number: 1-based page index.

        Returns:
            List of :class:`RawTable` objects from this page.
        """
        # ── Rasterise page ────────────────────────────────────────────────────
        try:
            from pdf2image import convert_from_path  # type: ignore
        except ImportError:
            logger.error("pdf2image not installed — cannot process scanned pages.")
            return []

        try:
            images = convert_from_path(
                self._proc.pdf_path,
                dpi=OCR_DPI,
                first_page=page_number,
                last_page=page_number,
                userpw=self._proc._password or "",
            )
        except Exception as exc:
            logger.error("pdf2image conversion failed on page %d: %s", page_number, exc)
            return []

        if not images:
            return []

        pil_image = images[0]

        # ── img2table + Tesseract ─────────────────────────────────────────────
        try:
            from img2table.document import Image as Img2TableImage  # type: ignore
            from img2table.ocr import TesseractOCR  # type: ignore
        except ImportError:
            logger.warning(
                "img2table not installed — falling back to pytesseract plain text on page %d.",
                page_number,
            )
            return self._ocr_fallback_pytesseract(pil_image, page_number)

        # Save PIL image to an in-memory buffer so img2table can use it
        import io

        buf = io.BytesIO()
        pil_image.save(buf, format="PNG")
        buf.seek(0)

        try:
            ocr = TesseractOCR()
            doc = Img2TableImage(src=buf)
            result = doc.extract_tables(
                ocr=ocr,
                implicit_rows=True,
                borderless_tables=True,
            )
        except Exception as exc:
            logger.error("img2table extraction failed on page %d: %s", page_number, exc)
            return self._ocr_fallback_pytesseract(pil_image, page_number)

        tables: List[RawTable] = []
        for t_idx, ext_table in enumerate(result):
            try:
                df = ext_table.df
                if df is None or df.empty:
                    continue
                # First row → headers
                headers = [str(c) if c else "" for c in df.columns.tolist()]
                rt = RawTable(
                    page_number=page_number,
                    table_index=t_idx,
                    headers=headers,
                    dataframe=df,
                    source="ocr",
                )
                tables.append(rt)
                logger.debug(
                    "OCR table %d on page %d — %d rows × %d cols.",
                    t_idx,
                    page_number,
                    len(df),
                    len(headers),
                )
            except Exception as exc:
                logger.warning(
                    "Failed to process OCR table %d on page %d: %s",
                    t_idx,
                    page_number,
                    exc,
                )

        return tables

    def _ocr_fallback_pytesseract(self, pil_image, page_number: int) -> List[RawTable]:
        """
        Minimal fallback: extract a single-column table from raw OCR text.

        Used when img2table is unavailable.  Not ideal for complex tables but
        ensures *something* is captured from scanned pages.

        Args:
            pil_image:   PIL Image of the page.
            page_number: 1-based page index.

        Returns:
            Zero or one :class:`RawTable` instances.
        """
        try:
            import pytesseract  # type: ignore
        except ImportError:
            logger.error(
                "pytesseract not installed — skipping OCR on page %d.", page_number
            )
            return []

        try:
            text = pytesseract.image_to_string(pil_image)
        except Exception as exc:
            logger.error("pytesseract failed on page %d: %s", page_number, exc)
            return []

        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        if not lines:
            return []

        df = pd.DataFrame({"Text": lines})
        rt = RawTable(
            page_number=page_number,
            table_index=0,
            headers=["Text"],
            dataframe=df,
            source="ocr_fallback",
        )
        return [rt]

    # ── Shared helper ─────────────────────────────────────────────────────────

    @staticmethod
    def _raw_to_rawtable(
        raw: list,
        page_number: int,
        table_index: int,
        source: str,
    ) -> Optional[RawTable]:
        """
        Convert a pdfplumber list-of-lists table into a :class:`RawTable`.

        The first non-empty row is treated as the header row.

        Args:
            raw:         pdfplumber table (list of list of str | None).
            page_number: 1-based page number.
            table_index: 0-based table index on the page.
            source:      Extraction method label.

        Returns:
            :class:`RawTable` or ``None`` if the table is trivially empty.
        """
        if not raw or len(raw) < 2:
            return None

        # Normalise cell values
        cleaned: list[list[str]] = [
            [str(cell).strip() if cell is not None else "" for cell in row]
            for row in raw
        ]

        # First row → headers
        headers = cleaned[0]
        if not any(headers):
            return None

        rows = cleaned[1:]
        ncols = len(headers)

        # Pad / truncate rows to match header width
        norm_rows = [(row + [""] * ncols)[:ncols] for row in rows]

        df = pd.DataFrame(norm_rows, columns=headers)

        # Drop rows that are entirely empty
        df = df[df.apply(lambda r: r.str.strip().any(), axis=1)].reset_index(drop=True)

        if df.empty:
            return None

        logger.debug(
            "Digital table %d on page %d — %d rows × %d cols.",
            table_index,
            page_number,
            len(df),
            ncols,
        )
        return RawTable(
            page_number=page_number,
            table_index=table_index,
            headers=headers,
            dataframe=df,
            source=source,
        )
