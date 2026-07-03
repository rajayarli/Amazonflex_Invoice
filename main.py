"""
main.py
~~~~~~~

PySide6 GUI for Amazon Flex invoice scraper (GUI-only).

- Enter email/password.
- Click "Start" to run in background (UI stays responsive).
 - The Excel and CSV files are saved automatically in your home folder.

Depends on: PySide6, pandas, selenium, xlsxwriter, python-dotenv
"""

from __future__ import annotations

import os, sys, importlib.util
from pathlib import Path

# --- Ensure local modules (e.g., automation.py) are importable when frozen ---
def _ensure_local_module_on_path(mod_name: str, filename: str) -> None:
    bases = []

    # 1) PyInstaller onefile temp dir
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass and meipass not in bases:
        bases.append(meipass)

    # 2) Executable dir (PyInstaller onedir / .app -> Contents/MacOS)
    if getattr(sys, "frozen", False):
        exec_dir = os.path.dirname(sys.executable)
        for cand in [
            exec_dir,
            os.path.join(exec_dir, "_internal"),
            os.path.normpath(os.path.join(exec_dir, "..", "Resources")),  # macOS app bundle Resources
            os.path.normpath(os.path.join(exec_dir, "..")),                 # Contents
            os.path.normpath(os.path.join(exec_dir, "..", "..")),         # .app root
        ]:
            if cand and cand not in bases:
                bases.append(cand)
    
    # 3) Dev / source dir
    src_dir = os.path.dirname(os.path.abspath(__file__))
    if src_dir not in bases:
        bases.append(src_dir)

    # Add to sys.path
    for b in bases:
        if b not in sys.path:
            sys.path.insert(0, b)

    # Try normal import first
    try:
        __import__(mod_name)
        return
    except Exception:
        pass

    # Try direct file load from candidate bases
    for b in bases:
        mod_path = os.path.join(b, filename)
        if os.path.exists(mod_path):
            spec = importlib.util.spec_from_file_location(mod_name, mod_path)
            if spec and spec.loader:
                module = importlib.util.module_from_spec(spec)
                sys.modules[mod_name] = module
                spec.loader.exec_module(module)
                return

_ensure_local_module_on_path("automation", "automation.py")
from automation import DEFAULT_END_DATE, DEFAULT_START_DATE, scrape_invoices
import traceback
from typing import Optional

from PySide6.QtCore import QThread, Signal, Qt
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QGridLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit, QCheckBox,
    QMessageBox, QHBoxLayout
)



class ScrapeWorker(QThread):
    progress = Signal(str)
    finished = Signal(bool, str, str)  # success, message, excel_path

    def __init__(self, email: str, password: str, excel_path: str):
        super().__init__()
        self.email = email
        self.password = password
        self.excel_path = excel_path

    def _log(self, msg: str):
        self.progress.emit(msg)

    def run(self):
        try:
            def logger(msg: str):
                self._log(msg)

            self._log(
                "Starting scrape… Chrome will open. Complete MFA if prompted. "
                "The app will set the date range and search automatically."
            )
            self._log(f"Using default date range: {DEFAULT_START_DATE} to {DEFAULT_END_DATE}")
            scrape_invoices(
                email=self.email,
                password=self.password,
                excel_path=self.excel_path,
                start_date=DEFAULT_START_DATE,
                end_date=DEFAULT_END_DATE,
                logger=logger,
            )
            self.finished.emit(True, "Scrape complete.", self.excel_path)
        except Exception as e:
            tb = traceback.format_exc()
            self.progress.emit(tb)
            self.finished.emit(False, f"Error: {e}", self.excel_path)


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Amazon Flex Invoice Scraper (GUI)")
        self._build_ui()
        self.worker: Optional[ScrapeWorker] = None

    def _build_ui(self):
        layout = QVBoxLayout(self)

        grid = QGridLayout()
        row = 0

        # Email / Password
        grid.addWidget(QLabel("Amazon Email"), row, 0)
        self.email_edit = QLineEdit()
        grid.addWidget(self.email_edit, row, 1); row += 1

        grid.addWidget(QLabel("Amazon Password"), row, 0)
        self.pass_edit = QLineEdit(); self.pass_edit.setEchoMode(QLineEdit.Password)
        grid.addWidget(self.pass_edit, row, 1); row += 1

        layout.addLayout(grid)

        # Buttons
        btn_row = QHBoxLayout()
        self.start_btn = QPushButton("Start")
        self.start_btn.clicked.connect(self._start)
        btn_row.addWidget(self.start_btn)

        layout.addLayout(btn_row)

        # Log area
        self.log = QTextEdit(); self.log.setReadOnly(True)
        self.log.setMinimumHeight(220)
        layout.addWidget(self.log)

        self.setLayout(layout)
        self.resize(700, 520)

    def _start(self):
        email = self.email_edit.text().strip()
        password = self.pass_edit.text().strip()

        if not email or not password:
            QMessageBox.warning(self, "Missing Info", "Please enter your Amazon email and password.")
            return

        excel_path = str((Path.home() / "Amazon_Flex_Invoices.xlsx").resolve())
        csv_path = str(Path(excel_path).with_suffix(".csv"))

        # Start background worker
        self.start_btn.setEnabled(False)
        self.log.clear()
        self._append_log("Launching worker…")
        self._append_log(f"Excel will be saved to: {excel_path}")
        self._append_log(f"CSV will be saved to: {csv_path}")

        self.worker = ScrapeWorker(
            email=email,
            password=password,
            excel_path=excel_path,
        )
        self.worker.progress.connect(self._append_log)
        self.worker.finished.connect(self._finished)
        self.worker.start()

    def _append_log(self, msg: str):
        self.log.append(msg)

    def _finished(self, success: bool, message: str, excel_path: str):
        self.start_btn.setEnabled(True)
        if success:
            csv_path = str(Path(excel_path).with_suffix(".csv"))
            self._append_log(message)
            QMessageBox.information(
                self, "Done",
                f"Scraping finished.\nExcel saved to:\n{excel_path}\n\nCSV saved to:\n{csv_path}"
            )
        else:
            self._append_log(message)
            QMessageBox.critical(self, "Error", message)

    # convenience if you want to hook Enter key
    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Return, Qt.Key_Enter):
            self._start()
        else:
            super().keyPressEvent(e)


def main() -> None:
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
