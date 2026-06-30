"""
pdf_processor.py — PDF loading, type detection, and password management.

Responsibilities:
  • Open a PDF (plain or password-protected)
  • Detect whether a page is digital or scanned
  • Expose per-page access used by the extraction pipeline
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Optional

import pdfplumber
import pypdf
from pypdf.errors import FileNotDecryptedError

from config import DIGITAL_TEXT_THRESHOLD
from utils import get_logger

logger = get_logger(__name__)


# ─── Public data structures ───────────────────────────────────────────────────


@dataclass
class PDFInfo:
    """Metadata and state associated with an opened PDF."""

    path: str
    total_pages: int
    is_encrypted: bool = False
    password_required: bool = False
    password: Optional[str] = None
    title: Optional[str] = None
    author: Optional[str] = None

    def __str__(self) -> str:  # pragma: no cover
        return (
            f"PDFInfo(pages={self.total_pages}, encrypted={self.is_encrypted}, "
            f"path='{os.path.basename(self.path)}')"
        )


@dataclass
class PageResult:
    """Outcome of inspecting a single PDF page."""

    page_number: int  # 1-based
    is_scanned: bool = False
    text_length: int = 0


# ─── PDFProcessor ─────────────────────────────────────────────────────────────


class PDFProcessor:
    """
    Central class for opening and inspecting PDF files.

    Usage::

        proc = PDFProcessor("report.pdf")
        info = proc.open()                     # raises on error
        proc.unlock("secret")                  # only if info.password_required
        page_type = proc.detect_page_type(3)   # 1-based page number
        proc.close()

    The processor is also usable as a context manager::

        with PDFProcessor("report.pdf") as proc:
            info = proc.open()
            ...
    """

    def __init__(self, pdf_path: str) -> None:
        if not pdf_path:
            raise ValueError("pdf_path must not be empty.")
        self.pdf_path = os.path.abspath(pdf_path)
        self._pypdf_reader: Optional[pypdf.PdfReader] = None
        self._plumber_pdf: Optional[pdfplumber.PDF] = None
        self._password: Optional[str] = None

    # ── Lifecycle ─────────────────────────────────────────────────────────────

    def open(self) -> PDFInfo:
        """
        Open the PDF and return basic metadata.

        Raises:
            FileNotFoundError: If the file does not exist.
            ValueError: If the path is not a ``.pdf`` file.
            RuntimeError: If the file cannot be opened (corrupted / invalid).

        Returns:
            :class:`PDFInfo` describing the document.
        """
        if not os.path.exists(self.pdf_path):
            raise FileNotFoundError(f"File not found: {self.pdf_path}")

        if not self.pdf_path.lower().endswith(".pdf"):
            raise ValueError(f"Not a PDF file: {self.pdf_path}")

        logger.info("Opening PDF: %s", self.pdf_path)

        try:
            self._pypdf_reader = pypdf.PdfReader(self.pdf_path)
        except Exception as exc:
            raise RuntimeError(f"Cannot open PDF — {exc}") from exc

        is_encrypted = self._pypdf_reader.is_encrypted
        password_required = False

        if is_encrypted:
            logger.info("PDF is encrypted.")
            # Try opening with empty password first (some PDFs have no real lock)
            try:
                result = self._pypdf_reader.decrypt("")
                if result == pypdf.PasswordType.NOT_DECRYPTED:
                    password_required = True
                else:
                    logger.info(
                        "PDF opened without a password (empty password accepted)."
                    )
            except Exception:
                password_required = True

        try:
            total_pages = len(self._pypdf_reader.pages) if not password_required else 0
        except Exception:
            total_pages = 0

        try:
            meta = self._pypdf_reader.metadata
        except (FileNotDecryptedError, Exception):
            meta = None

        title = getattr(meta, "title", None) if meta is not None else None
        author = getattr(meta, "author", None) if meta is not None else None

        info = PDFInfo(
            path=self.pdf_path,
            total_pages=total_pages,
            is_encrypted=is_encrypted,
            password_required=password_required,
            title=title,
            author=author,
        )
        logger.info(
            "PDF info — pages: %d, encrypted: %s, password_required: %s",
            info.total_pages,
            info.is_encrypted,
            info.password_required,
        )
        return info

    def unlock(self, password: str) -> bool:
        """
        Attempt to decrypt the PDF with *password*.

        Args:
            password: User-supplied password string.

        Returns:
            ``True`` if decryption succeeded, ``False`` otherwise.
        """
        if self._pypdf_reader is None:
            raise RuntimeError("Call open() before unlock().")

        logger.info("Attempting to decrypt PDF with supplied password.")
        try:
            result = self._pypdf_reader.decrypt(password)
            if result == pypdf.PasswordType.NOT_DECRYPTED:
                logger.warning("Incorrect password supplied.")
                return False
            self._password = password
            logger.info("PDF decrypted successfully (PasswordType=%s).", result)
            return True
        except Exception as exc:
            logger.error("Decryption error: %s", exc)
            return False

    def get_total_pages(self) -> int:
        """Return the total number of pages in the (possibly decrypted) PDF."""
        if self._pypdf_reader is None:
            raise RuntimeError("Call open() before get_total_pages().")
        return len(self._pypdf_reader.pages)

    def open_plumber(self) -> pdfplumber.PDF:
        """
        Open (or return cached) pdfplumber handle for the same file.

        pdfplumber is used for accurate table extraction on digital pages.

        Returns:
            :class:`pdfplumber.PDF` handle.
        """
        if self._plumber_pdf is None:
            kwargs: dict = {}
            if self._password:
                kwargs["password"] = self._password
            self._plumber_pdf = pdfplumber.open(self.pdf_path, **kwargs)
            logger.debug("pdfplumber handle opened.")
        return self._plumber_pdf

    def close(self) -> None:
        """Release all open file handles."""
        if self._plumber_pdf is not None:
            try:
                self._plumber_pdf.close()
            except Exception:
                pass
            self._plumber_pdf = None
        self._pypdf_reader = None
        logger.debug("PDFProcessor closed.")

    # ── Context manager ───────────────────────────────────────────────────────

    def __enter__(self) -> "PDFProcessor":
        return self

    def __exit__(self, *_) -> None:
        self.close()

    # ── Page type detection ───────────────────────────────────────────────────

    def detect_page_type(self, page_number: int) -> PageResult:
        """
        Determine whether *page_number* (1-based) is digital or scanned.

        A page is considered **scanned** when the extractable text character
        count falls below :data:`config.DIGITAL_TEXT_THRESHOLD`.

        Args:
            page_number: 1-based page index.

        Returns:
            :class:`PageResult` with ``is_scanned`` flag and text length.
        """
        if self._pypdf_reader is None:
            raise RuntimeError("Call open() before detect_page_type().")

        idx = page_number - 1
        page = self._pypdf_reader.pages[idx]

        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""

        text_len = len(text.strip())
        is_scanned = text_len < DIGITAL_TEXT_THRESHOLD

        logger.debug(
            "Page %d — text chars: %d — %s",
            page_number,
            text_len,
            "SCANNED" if is_scanned else "digital",
        )
        return PageResult(
            page_number=page_number,
            is_scanned=is_scanned,
            text_length=text_len,
        )
