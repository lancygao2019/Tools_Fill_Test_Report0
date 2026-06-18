#!/usr/bin/env python3
"""
GUI for fill_test_results.py — upload Log + Case Excel, auto-fill results and report.

Usage:
  python fill_test_results_gui.py
  fill_test_results_gui.bat   (Windows)
  ./fill_test_results_gui.sh  (macOS / Linux)
"""

from __future__ import annotations

import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    from fill_test_results import default_report_path, run_pipeline
except ImportError:
    print("Run this script from the same folder as fill_test_results.py", file=sys.stderr)
    sys.exit(1)


APP_TITLE = "Test Report Auto-Fill Tool"
LOG_FILE_TYPES = [("Log files", "*.txt *.log"), ("All files", "*.*")]
EXCEL_FILE_TYPES = [("Excel files", "*.xlsx"), ("All files", "*.*")]
REPORT_FILE_TYPES = [("Word report", "*.docx"), ("Markdown report", "*.md"), ("All files", "*.*")]


class FillResultsApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.minsize(640, 520)
        self.root.geometry("720x580")

        self.log_path = tk.StringVar()
        self.excel_path = tk.StringVar()
        self.run_name = tk.StringVar()
        self.output_excel = tk.StringVar()
        self.output_report = tk.StringVar()
        self.status = tk.StringVar(value="Ready — select Log and Case Excel files")
        self._busy = False

        self._build_ui()

    def _build_ui(self) -> None:
        pad = {"padx": 12, "pady": 4}
        frame = ttk.Frame(self.root, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text=APP_TITLE, font=("", 16, "bold")).pack(anchor=tk.W, pady=(0, 8))
        ttk.Label(
            frame,
            text="Upload a pytest Log and Case Excel to auto-fill test results and generate a report.",
            foreground="#555",
        ).pack(anchor=tk.W, pady=(0, 12))

        form = ttk.LabelFrame(frame, text="File Selection", padding=10)
        form.pack(fill=tk.X, pady=(0, 8))
        form.columnconfigure(1, weight=1)

        self._add_file_row(form, 0, "Log file *", self.log_path, self._browse_log, LOG_FILE_TYPES)
        self._add_file_row(form, 1, "Case Excel *", self.excel_path, self._browse_excel, EXCEL_FILE_TYPES)

        opts = ttk.LabelFrame(frame, text="Optional Settings", padding=10)
        opts.pack(fill=tk.X, pady=(0, 8))
        opts.columnconfigure(1, weight=1)

        ttk.Label(opts, text="Run name").grid(row=0, column=0, sticky=tk.W, **pad)
        ttk.Entry(opts, textvariable=self.run_name).grid(row=0, column=1, sticky=tk.EW, **pad)
        ttk.Label(opts, text='e.g. "3rd" — used for the Excel column header', foreground="#666").grid(
            row=0, column=2, sticky=tk.W, **pad
        )

        self._add_file_row(
            opts, 1, "Output Excel", self.output_excel, self._browse_output_excel, EXCEL_FILE_TYPES, save=True
        )
        self._add_file_row(
            opts, 2, "Output report", self.output_report, self._browse_output_report, REPORT_FILE_TYPES, save=True
        )
        ttk.Label(
            opts,
            text="Leave blank to overwrite the original Excel; report is saved next to the log by default",
            foreground="#666",
        ).grid(row=3, column=1, columnspan=2, sticky=tk.W, padx=12, pady=(0, 4))

        btn_row = ttk.Frame(frame)
        btn_row.pack(fill=tk.X, pady=8)
        self.run_btn = ttk.Button(btn_row, text="Run", command=self._on_run)
        self.run_btn.pack(side=tk.LEFT)
        ttk.Button(btn_row, text="Clear", command=self._on_clear).pack(side=tk.LEFT, padx=8)
        self.open_excel_btn = ttk.Button(btn_row, text="Open Excel", command=self._open_excel, state=tk.DISABLED)
        self.open_excel_btn.pack(side=tk.LEFT, padx=4)
        self.open_report_btn = ttk.Button(btn_row, text="Open Report", command=self._open_report, state=tk.DISABLED)
        self.open_report_btn.pack(side=tk.LEFT, padx=4)

        self.progress = ttk.Progressbar(frame, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 6))

        log_frame = ttk.LabelFrame(frame, text="Processing Log", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True)
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12, state=tk.DISABLED, wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, textvariable=self.status, foreground="#333").pack(anchor=tk.W, pady=(6, 0))

        self._last_output_excel: Path | None = None
        self._last_output_report: Path | None = None

    def _add_file_row(
        self,
        parent: ttk.LabelFrame,
        row: int,
        label: str,
        variable: tk.StringVar,
        command,
        filetypes: list[tuple[str, str]],
        *,
        save: bool = False,
    ) -> None:
        pad = {"padx": 6, "pady": 4}
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky=tk.W, **pad)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky=tk.EW, **pad)

        def browse() -> None:
            command(filetypes, save)

        ttk.Button(parent, text="Browse…", command=browse, width=8).grid(row=row, column=2, **pad)

    def _browse_log(self, filetypes: list[tuple[str, str]], _save: bool) -> None:
        path = filedialog.askopenfilename(title="Select Log file", filetypes=filetypes)
        if path:
            self.log_path.set(path)

    def _browse_excel(self, filetypes: list[tuple[str, str]], _save: bool) -> None:
        path = filedialog.askopenfilename(title="Select Case Excel file", filetypes=filetypes)
        if path:
            self.excel_path.set(path)

    def _browse_output_excel(self, filetypes: list[tuple[str, str]], save: bool) -> None:
        path = filedialog.asksaveasfilename(
            title="Select output Excel path",
            filetypes=filetypes,
            defaultextension=".xlsx",
        )
        if path:
            self.output_excel.set(path)

    def _browse_output_report(self, filetypes: list[tuple[str, str]], save: bool) -> None:
        path = filedialog.asksaveasfilename(
            title="Select output report path",
            filetypes=filetypes,
            defaultextension=".docx",
        )
        if path:
            self.output_report.set(path)

    def _append_log(self, message: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = tk.DISABLED if busy else tk.NORMAL
        self.run_btn.configure(state=state)
        if busy:
            self.progress.start(12)
            self.status.set("Processing…")
        else:
            self.progress.stop()

    def _on_clear(self) -> None:
        if self._busy:
            return
        self.log_path.set("")
        self.excel_path.set("")
        self.run_name.set("")
        self.output_excel.set("")
        self.output_report.set("")
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)
        self.open_excel_btn.configure(state=tk.DISABLED)
        self.open_report_btn.configure(state=tk.DISABLED)
        self._last_output_excel = None
        self._last_output_report = None
        self.status.set("Cleared")

    def _validate(self) -> tuple[Path, Path] | None:
        log = self.log_path.get().strip()
        excel = self.excel_path.get().strip()
        if not log:
            messagebox.showwarning(APP_TITLE, "Please select a Log file")
            return None
        if not excel:
            messagebox.showwarning(APP_TITLE, "Please select a Case Excel file")
            return None
        log_p, excel_p = Path(log), Path(excel)
        if not log_p.is_file():
            messagebox.showerror(APP_TITLE, f"Log file not found:\n{log_p}")
            return None
        if not excel_p.is_file():
            messagebox.showerror(APP_TITLE, f"Excel file not found:\n{excel_p}")
            return None
        return log_p, excel_p

    def _on_run(self) -> None:
        if self._busy:
            return
        validated = self._validate()
        if not validated:
            return

        log_p, excel_p = validated
        run_name = self.run_name.get().strip() or None
        out_excel_s = self.output_excel.get().strip()
        out_report_s = self.output_report.get().strip()
        out_excel = Path(out_excel_s) if out_excel_s else None
        out_report = Path(out_report_s) if out_report_s else None

        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)
        self._set_busy(True)
        self._append_log(f"Log:   {log_p}")
        self._append_log(f"Excel: {excel_p}")

        def worker() -> None:
            try:
                summary = run_pipeline(
                    log_p,
                    excel_p,
                    output_excel=out_excel,
                    output_report=out_report,
                    run_name=run_name,
                    backup=out_excel is None or out_excel == excel_p,
                )
                self.root.after(0, lambda: self._on_success(summary))
            except Exception as exc:
                self.root.after(0, lambda: self._on_error(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _on_success(self, summary: dict) -> None:
        self._set_busy(False)
        self._last_output_excel = summary["output_excel"]
        self._last_output_report = summary["output_report"]

        self._append_log("")
        self._append_log(f"Tests parsed: {summary['results_count']} (failed: {summary['failed_count']})")
        self._append_log(f"Sessions: {summary['sessions']}")
        self._append_log(f"Stage3 stats: {summary['stage3_stats']}")
        self._append_log(f"Non Stage stats: {summary['non_stage_stats']}")
        self._append_log("")
        self._append_log(f"Excel saved: {summary['output_excel']}")
        self._append_log(f"Report generated: {summary['output_report']}")
        self._append_log("Done.")

        self.open_excel_btn.configure(state=tk.NORMAL)
        self.open_report_btn.configure(state=tk.NORMAL)
        self.status.set("Completed")
        messagebox.showinfo(
            APP_TITLE,
            f"Completed!\n\nExcel:\n{summary['output_excel']}\n\nReport:\n{summary['output_report']}",
        )

    def _on_error(self, exc: Exception) -> None:
        self._set_busy(False)
        self._append_log(f"Error: {exc}")
        self.status.set("Failed")
        messagebox.showerror(APP_TITLE, str(exc))

    def _open_path(self, path: Path | None) -> None:
        if path is None or not path.is_file():
            messagebox.showwarning(APP_TITLE, "File not found")
            return
        try:
            if sys.platform == "darwin":
                subprocess.run(["open", str(path)], check=False)
            elif sys.platform == "win32":
                subprocess.run(["start", "", str(path)], shell=True, check=False)
            else:
                subprocess.run(["xdg-open", str(path)], check=False)
        except OSError as exc:
            messagebox.showerror(APP_TITLE, f"Unable to open file:\n{exc}")

    def _open_excel(self) -> None:
        self._open_path(self._last_output_excel)

    def _open_report(self) -> None:
        self._open_path(self._last_output_report)


def main() -> None:
    root = tk.Tk()
    try:
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("aqua")
        elif "vista" in style.theme_names():
            style.theme_use("vista")
    except tk.TclError:
        pass
    FillResultsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
