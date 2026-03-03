"""Desktop UI for image lookup enrichment."""

from __future__ import annotations

import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import List

from excel_enricher import enrich_products_excel
from ui_file_picker import build_output_path
from web_image_client import normalize_domains


class LookupApp:
    """Tkinter application for selecting file/domains and monitoring progress."""

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Product Image Lookup")
        self.root.geometry("860x620")

        self.file_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready")
        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress_text_var = tk.StringVar(value="0 / 0")

        self._events: "queue.Queue[tuple]" = queue.Queue()
        self._is_running = False

        self._build_ui()
        self.root.after(100, self._process_events)

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=14)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Excel File", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        file_row = ttk.Frame(frame)
        file_row.pack(fill="x", pady=(6, 12))
        ttk.Entry(file_row, textvariable=self.file_var).pack(side="left", fill="x", expand=True)
        ttk.Button(file_row, text="Browse", command=self._pick_file).pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="Allowed Domains (optional)", font=("Segoe UI", 10, "bold")).pack(
            anchor="w"
        )
        ttk.Label(
            frame,
            text="Use comma/new line separated values. Example: puma.com, adidas.com",
            foreground="#555555",
        ).pack(anchor="w", pady=(2, 4))
        self.domains_text = scrolledtext.ScrolledText(frame, height=4, wrap="word")
        self.domains_text.pack(fill="x", pady=(0, 12))

        control_row = ttk.Frame(frame)
        control_row.pack(fill="x", pady=(0, 10))
        self.start_button = ttk.Button(control_row, text="Start Lookup", command=self._start)
        self.start_button.pack(side="left")
        ttk.Label(control_row, textvariable=self.status_var).pack(side="left", padx=(12, 0))

        progress_row = ttk.Frame(frame)
        progress_row.pack(fill="x", pady=(2, 12))
        ttk.Progressbar(progress_row, variable=self.progress_var, maximum=100).pack(
            side="left", fill="x", expand=True
        )
        ttk.Label(progress_row, textvariable=self.progress_text_var).pack(side="left", padx=(10, 0))

        ttk.Label(frame, text="Live Logs", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.log_text = scrolledtext.ScrolledText(frame, height=20, state="disabled", wrap="word")
        self.log_text.pack(fill="both", expand=True, pady=(6, 0))

    def _pick_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Select products Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if path:
            self.file_var.set(path)

    def _parse_domains(self) -> List[str]:
        raw = self.domains_text.get("1.0", "end").strip()
        if not raw:
            return []
        pieces = [part.strip() for chunk in raw.splitlines() for part in chunk.split(",")]
        return normalize_domains(pieces)

    def _append_log(self, text: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{text}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _start(self) -> None:
        if self._is_running:
            return

        raw_path = self.file_var.get().strip()
        if not raw_path:
            messagebox.showerror("Missing file", "Please choose an Excel file first.")
            return

        input_file = Path(raw_path)
        if not input_file.exists() or not input_file.is_file():
            messagebox.showerror("Invalid file", "Please select a valid Excel file path.")
            return

        if input_file.suffix.lower() not in {".xlsx", ".xls"}:
            messagebox.showerror("Invalid file", "Selected file must be .xlsx or .xls.")
            return

        domains = self._parse_domains()
        try:
            output_file = build_output_path(input_file)
        except ValueError as exc:
            messagebox.showerror("Invalid output path", str(exc))
            return

        self._is_running = True
        self.start_button.configure(state="disabled")
        self.progress_var.set(0.0)
        self.progress_text_var.set("0 / 0")
        self.status_var.set("Running...")
        self._append_log(f"Input: {input_file}")
        self._append_log(f"Output: {output_file}")
        self._append_log(f"Domains: {', '.join(domains) if domains else 'Any'}")

        worker = threading.Thread(
            target=self._run_lookup_worker,
            args=(input_file, output_file, domains),
            daemon=True,
        )
        worker.start()

    def _run_lookup_worker(self, input_file: Path, output_file: Path, domains: List[str]) -> None:
        try:
            enrich_products_excel(
                input_file=input_file,
                output_file=output_file,
                domains=domains,
                progress_callback=self._on_progress,
                log_callback=self._on_log,
            )
            self._events.put(("done", str(output_file)))
        except Exception as exc:  # pylint: disable=broad-except
            self._events.put(("error", str(exc)))

    def _on_progress(self, processed: int, total: int, query: str) -> None:
        self._events.put(("progress", processed, total, query))

    def _on_log(self, message: str) -> None:
        self._events.put(("log", message))

    def _process_events(self) -> None:
        while True:
            try:
                event = self._events.get_nowait()
            except queue.Empty:
                break

            kind = event[0]
            if kind == "progress":
                _, processed, total, query = event
                percent = (processed / total * 100) if total else 0
                self.progress_var.set(percent)
                self.progress_text_var.set(f"{processed} / {total}")
                self.status_var.set(f"Processing: {query}")
            elif kind == "log":
                _, message = event
                self._append_log(message)
            elif kind == "done":
                _, output_file = event
                self._is_running = False
                self.start_button.configure(state="normal")
                self.status_var.set("Completed")
                self._append_log(f"Completed successfully: {output_file}")
            elif kind == "error":
                _, error_text = event
                self._is_running = False
                self.start_button.configure(state="normal")
                self.status_var.set("Failed")
                self._append_log(f"Failed: {error_text}")
                messagebox.showerror("Lookup failed", error_text)

        self.root.after(100, self._process_events)

    def run(self) -> None:
        self.root.mainloop()
