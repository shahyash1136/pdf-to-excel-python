from __future__ import annotations

import os
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Optional

from config import OUTPUT_DIR
from excel_writer import ExcelWriter
from pdf_processor import PDFProcessor
from table_extractor import TableExtractor
from table_merger import TableMerger
from utils import get_logger, Timer

logger = get_logger(__name__)


class PdfToExcelApp:
    """Simple desktop UI for converting PDF tables into Excel."""

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("PDF to Excel Converter")
        self.root.geometry("760x560")
        self.root.minsize(720, 520)
        self.root.configure(bg="#f4f7fb")

        self._theme = "light"
        self._processing_thread: Optional[threading.Thread] = None
        self._cancel_flag = [False]
        self._current_pdf: Optional[str] = None

        self._build_ui()
        self._apply_theme()
        self._enable_drag_drop()

    def run(self) -> None:
        self.root.mainloop()

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=20)
        container.pack(fill="both", expand=True)

        title = ttk.Label(
            container,
            text="PDF → Excel Extractor",
            font=("Segoe UI", 18, "bold"),
        )
        title.pack(anchor="w", pady=(0, 16))

        subtitle = ttk.Label(
            container,
            text="Select a PDF, extract its tables, and export them to Excel.",
            font=("Segoe UI", 10),
        )
        subtitle.pack(anchor="w", pady=(0, 20))

        self.theme_var = tk.StringVar(value="Light")
        theme_frame = ttk.Frame(container)
        theme_frame.pack(anchor="e", pady=(0, 12))
        ttk.Label(theme_frame, text="Theme:").pack(side="left")
        theme_combo = ttk.Combobox(
            theme_frame,
            textvariable=self.theme_var,
            values=["Light", "Dark"],
            state="readonly",
            width=10,
        )
        theme_combo.pack(side="left", padx=(6, 0))
        theme_combo.bind("<<ComboboxSelected>>", lambda _event: self._toggle_theme())

        file_frame = ttk.LabelFrame(container, text="1. Select PDF", padding=12)
        file_frame.pack(fill="x", pady=(0, 12))

        self.file_var = tk.StringVar()
        path_entry = ttk.Entry(file_frame, textvariable=self.file_var, width=70)
        path_entry.pack(side="left", fill="x", expand=True)

        browse_btn = ttk.Button(file_frame, text="Browse", command=self.browse_pdf)
        browse_btn.pack(side="left", padx=(8, 0))

        drop_hint = ttk.Label(
            file_frame,
            text="Tip: drag and drop a PDF onto the window when supported by your system.",
            foreground="#5b5b5b",
        )
        drop_hint.pack(anchor="w", pady=(8, 0))

        password_frame = ttk.LabelFrame(
            container, text="2. Password (if required)", padding=12
        )
        password_frame.pack(fill="x", pady=(0, 12))

        self.password_var = tk.StringVar()
        ttk.Label(password_frame, text="Password:").pack(side="left")
        self.password_entry = ttk.Entry(
            password_frame, textvariable=self.password_var, show="*", width=40
        )
        self.password_entry.pack(side="left", padx=(8, 0))

        actions_frame = ttk.Frame(container)
        actions_frame.pack(fill="x", pady=(0, 12))

        self.generate_btn = ttk.Button(
            actions_frame, text="Generate Excel", command=self.generate_excel
        )
        self.generate_btn.pack(side="left")

        self.cancel_btn = ttk.Button(
            actions_frame,
            text="Cancel",
            command=self.cancel_processing,
            state="disabled",
        )
        self.cancel_btn.pack(side="left", padx=(8, 0))

        self.open_output_btn = ttk.Button(
            actions_frame, text="Open Output Folder", command=self.open_output_folder
        )
        self.open_output_btn.pack(side="left", padx=(8, 0))

        progress_frame = ttk.LabelFrame(container, text="3. Progress", padding=12)
        progress_frame.pack(fill="x", pady=(0, 12))

        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress_bar = ttk.Progressbar(
            progress_frame, variable=self.progress_var, maximum=100
        )
        self.progress_bar.pack(fill="x")

        self.status_var = tk.StringVar(value="Ready")
        self.status_label = ttk.Label(
            container, textvariable=self.status_var, wraplength=700
        )
        self.status_label.pack(anchor="w", pady=(6, 4))

        self.summary_var = tk.StringVar(value="")
        self.summary_label = ttk.Label(
            container, textvariable=self.summary_var, wraplength=700
        )
        self.summary_label.pack(anchor="w", pady=(2, 0))

    def _toggle_theme(self) -> None:
        self._theme = "dark" if self.theme_var.get().lower() == "dark" else "light"
        self._apply_theme()

    def _apply_theme(self) -> None:
        if self._theme == "dark":
            bg = "#1f1f1f"
            fg = "#f5f5f5"
            widget_bg = "#2d2d2d"
            entry_bg = "#3a3a3a"
        else:
            bg = "#f4f7fb"
            fg = "#222222"
            widget_bg = "#ffffff"
            entry_bg = "#ffffff"

        self.root.configure(bg=bg)
        for widget in self.root.winfo_children():
            try:
                widget.configure(background=bg)
            except Exception:
                pass

        for child in self.root.winfo_children():
            for grandchild in child.winfo_children():
                try:
                    grandchild.configure(background=widget_bg, foreground=fg)
                except Exception:
                    pass

        try:
            self.root.option_add("*Font", "Segoe UI 10")
        except Exception:
            pass

        for widget in (
            self.file_var,
            self.password_var,
            self.status_var,
            self.summary_var,
        ):
            if widget is not None:
                pass

        try:
            self.password_entry.configure(background=entry_bg)
        except Exception:
            pass

    def browse_pdf(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Select a PDF file",
            filetypes=[("PDF Files", "*.pdf")],
        )
        if file_path:
            self.set_pdf_path(file_path)

    def set_pdf_path(self, path: str) -> None:
        self._current_pdf = path
        self.file_var.set(path)
        self.status_var.set(f"Selected: {os.path.basename(path)}")

    def _enable_drag_drop(self) -> None:
        try:
            self.root.drop_target_register("text/uri-list")
            self.root.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            logger.debug("Drag and drop is not available in this Tk build.")

    def _on_drop(self, event) -> None:
        data = event.data or ""
        file_path = data.strip().replace("{", "").replace("}", "")
        if file_path.startswith("file://"):
            file_path = file_path[8:]
        if file_path.lower().endswith(".pdf"):
            self.set_pdf_path(file_path)
        else:
            messagebox.showerror("Invalid file", "Please drop a PDF file.")

    def generate_excel(self) -> None:
        pdf_path = (self.file_var.get() or "").strip()
        if not pdf_path:
            messagebox.showerror("No PDF selected", "Please choose a PDF file first.")
            return

        if not os.path.isfile(pdf_path):
            messagebox.showerror("File not found", "The selected file does not exist.")
            return

        if not pdf_path.lower().endswith(".pdf"):
            messagebox.showerror("Invalid file", "Please select a PDF file.")
            return

        self._cancel_flag[0] = False
        self._set_processing_state(True)
        self.progress_var.set(0.0)
        self.status_var.set("Starting conversion...")
        self.summary_var.set("")

        self._processing_thread = threading.Thread(
            target=self._run_conversion,
            args=(pdf_path, self.password_var.get().strip()),
            daemon=True,
        )
        self._processing_thread.start()

    def cancel_processing(self) -> None:
        if self._processing_thread and self._processing_thread.is_alive():
            self._cancel_flag[0] = True
            self.status_var.set("Cancellation requested...")
            self.cancel_btn.configure(state="disabled")

    def _run_conversion(self, pdf_path: str, password: str) -> None:
        timer = Timer()
        try:
            logger.info("Starting conversion for %s", pdf_path)
            with PDFProcessor(pdf_path) as processor:
                info = processor.open()
                if self._cancel_flag[0]:
                    self._ui_update(lambda: self.status_var.set("Cancelled."))
                    return

                if info.password_required:
                    if not password:
                        error_message = "This PDF is password protected. Please enter the password and try again."
                        self._ui_update(lambda: self._show_error(error_message))
                        return
                    if not processor.unlock(password):
                        error_message = "Incorrect password. Please try again."
                        self._ui_update(lambda: self._show_error(error_message))
                        return

                if self._cancel_flag[0]:
                    self._ui_update(lambda: self.status_var.set("Cancelled."))
                    return

                self._ui_update(lambda: self.status_var.set("Extracting tables..."))
                extractor = TableExtractor(
                    processor,
                    progress_cb=self._progress_callback,
                    cancel_flag=self._cancel_flag,
                )
                raw_tables = extractor.extract_all()

                if self._cancel_flag[0]:
                    self._ui_update(lambda: self.status_var.set("Cancelled."))
                    return

                merger = TableMerger(raw_tables)
                merged_tables, stats = merger.merge()

                if self._cancel_flag[0]:
                    self._ui_update(lambda: self.status_var.set("Cancelled."))
                    return

                self._ui_update(
                    lambda: self.status_var.set("Writing Excel workbook...")
                )
                writer = ExcelWriter(pdf_path, output_dir=OUTPUT_DIR)
                output_path = writer.write(merged_tables)

                summary = (
                    f"Done in {timer.elapsed_str()} — "
                    f"{stats.total_raw_tables} table(s) found, "
                    f"{stats.total_merged} merged, "
                    f"{stats.worksheets_created} worksheet(s) created."
                )
                self._ui_update(lambda: self._show_success(output_path, summary))
        except Exception as exc:
            logger.exception("Conversion failed")
            error_message = str(exc)
            self._ui_update(lambda: self._show_error(error_message))
        finally:
            self._ui_update(lambda: self._set_processing_state(False))

    def _progress_callback(self, page_num: int, total_pages: int) -> None:
        if self._cancel_flag[0]:
            return
        percent = int((page_num / total_pages) * 100) if total_pages else 0
        self._ui_update(lambda: self.progress_var.set(float(percent)))
        self._ui_update(
            lambda: self.status_var.set(f"Processing page {page_num}/{total_pages}...")
        )

    def _ui_update(self, callback) -> None:
        if self.root.winfo_exists():
            self.root.after(0, callback)

    def _set_processing_state(self, is_running: bool) -> None:
        self.generate_btn.configure(state="disabled" if is_running else "normal")
        self.cancel_btn.configure(state="normal" if is_running else "disabled")
        self.open_output_btn.configure(state="disabled" if is_running else "normal")
        self.password_entry.configure(state="disabled" if is_running else "normal")
        self.progress_bar.configure(
            mode="indeterminate" if is_running else "determinate"
        )
        if not is_running:
            self.progress_var.set(
                100.0 if self.status_var.get().startswith("Done") else 0.0
            )

    def _show_success(self, output_path: str, summary: str) -> None:
        self.status_var.set(f"Completed successfully. Saved to {output_path}")
        self.summary_var.set(summary)
        messagebox.showinfo("Success", f"Excel file created:\n{output_path}")

    def _show_error(self, message: str) -> None:
        self.status_var.set(f"Error: {message}")
        self.summary_var.set("")
        messagebox.showerror("Processing failed", message)

    def open_output_folder(self) -> None:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        if os.name == "nt":
            os.startfile(OUTPUT_DIR)  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["xdg-open", OUTPUT_DIR])


if __name__ == "__main__":
    PdfToExcelApp().run()
