import csv
import html
import os
import sys
from datetime import datetime
from typing import Dict, List, Optional, Set, Tuple

import openpyxl
from PyQt6.QtCore import QPoint, Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QTextDocument
from PyQt6.QtPrintSupport import QPrintPreviewDialog, QPrinter
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from contact_finder import ContactFinderWorker
from database import BASE_DIR, DB_FILE, GSTDatabase, GSTIN_REGEX, is_valid_gstin, lookup_pincode_api
from excel_scanner import ScannedGSTItem, scan_excel_files
from gst_fetcher import GSTFetchWorker


APP_STYLESHEET = """
QMainWindow, QDialog, QMessageBox {
    background-color: #f4f6f9;
    color: #111827;
}
QWidget {
    color: #111827;
}
QLabel, QCheckBox {
    color: #111827;
}
QTabWidget::pane {
    border: 1px solid #d0d7de;
    background: #ffffff;
    border-radius: 6px;
}
QTabBar::tab {
    background: #e9eef5;
    color: #2c3e50;
    padding: 10px 20px;
    margin-right: 4px;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    font-weight: bold;
    font-size: 13px;
}
QTabBar::tab:selected {
    background: #1f4e78;
    color: #ffffff;
}
QPushButton {
    background-color: #2b6cb0;
    color: white;
    border: none;
    padding: 7px 14px;
    border-radius: 5px;
    font-weight: bold;
    font-size: 12px;
}
QPushButton:hover {
    background-color: #2c5282;
}
QPushButton:disabled {
    background-color: #cbd5e0;
    color: #718096;
}
QPushButton#btnSuccess {
    background-color: #2f855a;
}
QPushButton#btnSuccess:hover {
    background-color: #276749;
}
QPushButton#btnDanger {
    background-color: #c53030;
}
QPushButton#btnDanger:hover {
    background-color: #9b2c2c;
}
QPushButton#btnWarning {
    background-color: #d97706;
}
QPushButton#btnWarning:hover {
    background-color: #b45309;
}
QPushButton#btnSecondary {
    background-color: #4a5568;
}
QPushButton#btnSecondary:hover {
    background-color: #2d3748;
}
QLineEdit, QComboBox, QPlainTextEdit {
    border: 1px solid #cbd5e0;
    border-radius: 4px;
    padding: 5px 8px;
    background: #ffffff;
    color: #111827;
    font-size: 12px;
}
QComboBox QAbstractItemView {
    background-color: #ffffff;
    color: #111827;
    selection-background-color: #bee3f8;
    selection-color: #111827;
}
QTableWidget {
    gridline-color: #e2e8f0;
    background-color: #ffffff;
    alternate-background-color: #f8fafc;
    color: #111827;
    selection-background-color: #bee3f8;
    selection-color: #111827;
    font-size: 12px;
}
QProgressBar {
    border: 1px solid #cbd5e0;
    border-radius: 4px;
    background-color: #edf2f7;
    color: #111827;
    text-align: center;
    font-weight: bold;
}
QProgressBar::chunk {
    background-color: #2b6cb0;
}
QHeaderView::section {
    background-color: #2d3748;
    color: #ffffff;
    padding: 6px;
    font-weight: bold;
    border: none;
    border-right: 1px solid #4a5568;
}
QScrollBar:vertical {
    background: #edf2f7;
    width: 14px;
    margin: 0px;
}
QScrollBar::handle:vertical {
    background: #718096;
    min-height: 28px;
    border-radius: 5px;
}
QScrollBar::handle:vertical:hover {
    background: #4a5568;
}
QScrollBar:horizontal {
    background: #edf2f7;
    height: 14px;
    margin: 0px;
}
QScrollBar::handle:horizontal {
    background: #718096;
    min-width: 28px;
    border-radius: 5px;
}
QScrollBar::handle:horizontal:hover {
    background: #4a5568;
}
"""


class ExcelScanWorker(QThread):
    """Background thread for scanning multiple Excel/CSV workbooks."""

    progress_signal = pyqtSignal(int, int, str)
    finished_signal = pyqtSignal(list)

    def __init__(self, file_paths: List[str], existing_gstins: set):
        super().__init__()
        self.file_paths = file_paths
        self.existing_gstins = existing_gstins
        self._stop = False

    def stop(self) -> None:
        self._stop = True

    def run(self) -> None:
        results = scan_excel_files(
            self.file_paths,
            self.existing_gstins,
            progress_cb=lambda c, t, msg: self.progress_signal.emit(c, t, msg),
            should_stop=lambda: self._stop,
        )
        self.finished_signal.emit(results)


class PinLookupWorker(QThread):
    """Background worker to fill missing District/State using free India Post PIN API."""

    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal(int)

    def __init__(self, db_path: str):
        super().__init__()
        self.db_path = db_path

    def run(self) -> None:
        db = GSTDatabase(self.db_path)
        missing = db.get_records_missing_location()
        total = len(missing)
        updated = 0
        cache: Dict[str, Tuple[str, str]] = {}
        for idx, rec in enumerate(missing, 1):
            pin = (rec.get("pincode") or "").strip()
            if pin not in cache:
                cache[pin] = lookup_pincode_api(pin)
            dist, st = cache[pin]
            if dist or st:
                db.update_location_fields(rec["id"], dist, st)
                updated += 1
            self.progress_signal.emit(idx, total)
        self.finished_signal.emit(updated)


class ExcelHeaderFilterPopup(QDialog):
    """Excel-like column header filter popup with Sort, Search, and Value Checkboxes."""

    def __init__(
        self,
        parent,
        col_name: str,
        all_values: List[str],
        active_values: Optional[Set[str]],
    ):
        super().__init__(parent, Qt.WindowType.Popup)
        self.setMinimumSize(270, 360)
        self.result_action: Optional[str] = None  # "apply", "clear", "sort_asc", "sort_desc"
        self.selected_values: Optional[Set[str]] = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        title = QLabel(f"Filter: {col_name}")
        title.setStyleSheet("font-weight: bold; color: #1f4e78; font-size: 13px;")
        layout.addWidget(title)

        # Sort buttons
        sort_row = QHBoxLayout()
        sort_asc = QPushButton("Sort A → Z")
        sort_asc.setObjectName("btnSecondary")
        sort_asc.clicked.connect(lambda: self._finish("sort_asc"))
        sort_desc = QPushButton("Sort Z → A")
        sort_desc.setObjectName("btnSecondary")
        sort_desc.clicked.connect(lambda: self._finish("sort_desc"))
        sort_row.addWidget(sort_asc)
        sort_row.addWidget(sort_desc)
        layout.addLayout(sort_row)

        # Search box
        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText("Search values...")
        self.search_box.textChanged.connect(self._filter_list)
        layout.addWidget(self.search_box)

        # Select All checkbox
        self.select_all_chk = QCheckBox("(Select All)")
        self.select_all_chk.setChecked(active_values is None)
        self.select_all_chk.stateChanged.connect(self._toggle_select_all)
        layout.addWidget(self.select_all_chk)

        # Value list
        self.list_widget = QListWidget()
        unique_sorted = sorted(set(all_values), key=lambda x: (x == "", x.lower()))
        for val in unique_sorted:
            label = val if val != "" else "(Blank)"
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, val)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            checked = True if active_values is None else (val in active_values)
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.list_widget.addItem(item)
        layout.addWidget(self.list_widget)

        # Bottom buttons
        btn_row = QHBoxLayout()
        clear_btn = QPushButton("Clear Filter")
        clear_btn.setObjectName("btnWarning")
        clear_btn.clicked.connect(lambda: self._finish("clear"))

        apply_btn = QPushButton("Apply")
        apply_btn.setObjectName("btnSuccess")
        apply_btn.clicked.connect(lambda: self._finish("apply"))

        btn_row.addWidget(clear_btn)
        btn_row.addWidget(apply_btn)
        layout.addLayout(btn_row)

    def _filter_list(self, text: str) -> None:
        q = text.strip().lower()
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            item.setHidden(q not in item.text().lower())

    def _toggle_select_all(self, state: int) -> None:
        chk = Qt.CheckState.Checked if state == Qt.CheckState.Checked.value else Qt.CheckState.Unchecked
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if not item.isHidden():
                item.setCheckState(chk)

    def _finish(self, action: str) -> None:
        self.result_action = action
        if action == "apply":
            chosen = set()
            all_checked = True
            for i in range(self.list_widget.count()):
                item = self.list_widget.item(i)
                if item.checkState() == Qt.CheckState.Checked:
                    chosen.add(item.data(Qt.ItemDataRole.UserRole))
                else:
                    all_checked = False
            self.selected_values = None if all_checked else chosen
        self.accept()


class PrintColumnsDialog(QDialog):
    """Dialog to let the user choose which columns to include when printing."""

    def __init__(self, parent, columns: List[Tuple[str, str]], preselected: Optional[List[str]] = None):
        super().__init__(parent)
        self.setWindowTitle("Print Settings — Select Columns")
        self.setMinimumSize(360, 440)
        self.columns = columns

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Select the columns you want to include in Print / PDF:"))

        quick_row = QHBoxLayout()
        all_btn = QPushButton("Select All")
        all_btn.clicked.connect(lambda: self._set_all(True))
        none_btn = QPushButton("Deselect All")
        none_btn.setObjectName("btnSecondary")
        none_btn.clicked.connect(lambda: self._set_all(False))
        quick_row.addWidget(all_btn)
        quick_row.addWidget(none_btn)
        layout.addLayout(quick_row)

        self.list_widget = QListWidget()
        default_keys = set(
            preselected
            or ["gstin", "legal_name", "trade_name", "phone_no", "email", "pincode", "district", "state", "status"]
        )
        for key, label in columns:
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, key)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if key in default_keys else Qt.CheckState.Unchecked
            )
            self.list_widget.addItem(item)
        layout.addWidget(self.list_widget)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self._validate_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _set_all(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.list_widget.count()):
            self.list_widget.item(i).setCheckState(state)

    def _validate_accept(self) -> None:
        if not self.get_selected_columns():
            QMessageBox.warning(self, "Select Columns", "Please select at least one column to print.")
            return
        self.accept()

    def get_selected_columns(self) -> List[Tuple[str, str]]:
        chosen = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                chosen.append((item.data(Qt.ItemDataRole.UserRole), item.text()))
        return chosen


class AutoContactFinderDialog(QDialog):
    """Dialog to auto-fetch Contact No using Google Places/Maps Scraper + DuckDuckGo fallback."""

    def __init__(self, parent, selected_records: List[Dict], missing_records: List[Dict], on_update_cb):
        super().__init__(parent)
        self.setWindowTitle("Auto Contact No Finder (Google Maps + DuckDuckGo)")
        self.setMinimumSize(580, 460)
        self.selected_records = selected_records
        self.missing_records = missing_records
        self.on_update_cb = on_update_cb
        self.worker: Optional[ContactFinderWorker] = None

        layout = QVBoxLayout(self)

        info = QLabel(
            "Trade Name + District/PIN Code se automatically 10-digit Contact No dhundh kar SQLite me fill karega."
        )
        info.setWordWrap(True)
        info.setStyleSheet("color: #1f4e78; font-weight: bold;")
        layout.addWidget(info)

        form = QFormLayout()
        self.scope_cb = QComboBox()
        if selected_records:
            self.scope_cb.addItem(f"Selected Rows ({len(selected_records)})", "selected")
        self.scope_cb.addItem(f"All Visible Rows Missing Contact No ({len(missing_records)})", "missing")
        form.addRow("Target Rows:", self.scope_cb)

        self.gmaps_chk = QCheckBox("Google Business / Maps (Headless Chrome)")
        self.gmaps_chk.setChecked(True)
        self.b2b_chk = QCheckBox("IndiaMART, Justdial & TradeIndia (B2B Search + Page Scan)")
        self.b2b_chk.setChecked(True)
        self.ddg_chk = QCheckBox("General Web Search Fallback (DuckDuckGo + 10-digit RegEx)")
        self.ddg_chk.setChecked(True)
        form.addRow("Source 1:", self.gmaps_chk)
        form.addRow("Source 2:", self.b2b_chk)
        form.addRow("Source 3:", self.ddg_chk)

        self.api_key_edit = QLineEdit()
        self.api_key_edit.setPlaceholderText("Optional: Google Places API Key (blank chhodein free mode ke liye)")
        form.addRow("Google API Key:", self.api_key_edit)
        layout.addLayout(form)

        btn_row = QHBoxLayout()
        self.start_btn = QPushButton("🚀 Start Finding Contacts")
        self.start_btn.setObjectName("btnSuccess")
        self.start_btn.clicked.connect(self._start)

        self.stop_btn = QPushButton("⏹ Stop")
        self.stop_btn.setObjectName("btnDanger")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self._stop)

        btn_row.addWidget(self.start_btn)
        btn_row.addWidget(self.stop_btn)
        layout.addLayout(btn_row)

        self.progress = QProgressBar()
        self.progress.setValue(0)
        layout.addWidget(self.progress)

        self.log_area = QPlainTextEdit()
        self.log_area.setReadOnly(True)
        self.log_area.setStyleSheet("background-color: #1a202c; color: #e2e8f0; font-family: Consolas;")
        layout.addWidget(self.log_area)

    def _start(self) -> None:
        scope = self.scope_cb.currentData()
        targets = self.selected_records if scope == "selected" else self.missing_records
        if not targets:
            QMessageBox.information(self, "No Records", "Is scope me koi record nahi mila.")
            return
        if (
            not self.gmaps_chk.isChecked()
            and not self.b2b_chk.isChecked()
            and not self.ddg_chk.isChecked()
            and not self.api_key_edit.text().strip()
        ):
            QMessageBox.warning(self, "Select Method", "Kam se kam ek search method select karein.")
            return

        self.start_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress.setValue(0)
        self.log_area.appendPlainText(f"🚀 Starting contact search for {len(targets)} record(s)...")

        self.worker = ContactFinderWorker(
            records=targets,
            db_path=DB_FILE,
            use_google_maps=self.gmaps_chk.isChecked(),
            use_b2b=self.b2b_chk.isChecked(),
            use_duckduckgo=self.ddg_chk.isChecked(),
            google_api_key=self.api_key_edit.text().strip(),
        )
        self.worker.log_signal.connect(self.log_area.appendPlainText)
        self.worker.progress_signal.connect(self._on_progress)
        self.worker.record_updated_signal.connect(self.on_update_cb)
        self.worker.finished_signal.connect(self._on_finished)
        self.worker.start()

    def _stop(self) -> None:
        if self.worker:
            self.worker.stop()
            self.stop_btn.setEnabled(False)

    def _on_progress(self, cur: int, total: int) -> None:
        if total > 0:
            self.progress.setValue(int((cur / total) * 100))

    def _on_finished(self, updated: int, total: int) -> None:
        self.progress.setValue(100)
        self.start_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.log_area.appendPlainText(f"\n🎉 Complete! Updated {updated}/{total} record(s).")
        self.on_update_cb()

    def closeEvent(self, event) -> None:
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.worker.wait(2000)
        super().closeEvent(event)


class RecordEditDialog(QDialog):
    """Dialog to add or edit a GST record in SQLite."""

    def __init__(self, parent=None, record: Optional[Dict] = None):
        super().__init__(parent)
        self.record = record or {}
        self.setWindowTitle("Edit GST Record" if record else "Add New GST Record")
        self.setMinimumWidth(560)

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.gstin_edit = QLineEdit(self.record.get("gstin", ""))
        self.gstin_edit.setMaxLength(15)
        self.gstin_edit.setPlaceholderText("15-character GSTIN (e.g. 10DYSPK7135P1ZT)")
        self.legal_edit = QLineEdit(self.record.get("legal_name", ""))
        self.trade_edit = QLineEdit(self.record.get("trade_name", ""))
        self.date_edit = QLineEdit(self.record.get("effective_date", ""))
        self.const_edit = QLineEdit(self.record.get("constitution", ""))
        self.status_edit = QLineEdit(self.record.get("status", ""))
        self.admin_edit = QLineEdit(self.record.get("admin_office", ""))
        self.addr_edit = QLineEdit(self.record.get("principal_address", ""))
        self.activity_edit = QLineEdit(self.record.get("core_activity", ""))

        self.phone_edit = QPlainTextEdit(self.record.get("phone_no", ""))
        self.phone_edit.setFixedHeight(54)
        self.phone_edit.setPlaceholderText("Multiple contact numbers comma ya new line me likhein (e.g. 9876543210, 9123456789)")

        self.email_edit = QLineEdit(self.record.get("email", ""))
        self.email_edit.setPlaceholderText("party@example.com (multiple comma-separated)")

        self.pincode_edit = QLineEdit(self.record.get("pincode", ""))
        self.pincode_edit.setMaxLength(6)
        self.pincode_edit.setPlaceholderText("Auto-extracted from Principal Address (6 digits)")

        self.district_edit = QLineEdit(self.record.get("district", ""))
        self.state_edit = QLineEdit(self.record.get("state", ""))
        self.source_edit = QLineEdit(self.record.get("source_file", ""))

        form.addRow("GSTIN *:", self.gstin_edit)
        form.addRow("Legal Name:", self.legal_edit)
        form.addRow("Trade Name:", self.trade_edit)
        form.addRow("Contact No (Multi):", self.phone_edit)
        form.addRow("Email:", self.email_edit)
        form.addRow("Pin Code:", self.pincode_edit)
        form.addRow("District:", self.district_edit)
        form.addRow("State:", self.state_edit)
        form.addRow("Effective Date:", self.date_edit)
        form.addRow("Constitution:", self.const_edit)
        form.addRow("Status:", self.status_edit)
        form.addRow("Admin Office:", self.admin_edit)
        form.addRow("Principal Address:", self.addr_edit)
        form.addRow("Core Activity:", self.activity_edit)
        form.addRow("Source File:", self.source_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self._validate_and_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _validate_and_accept(self) -> None:
        gstin = self.gstin_edit.text().strip().upper()
        if len(gstin) != 15:
            QMessageBox.warning(self, "Invalid GSTIN", "GSTIN must be exactly 15 characters long.")
            return
        self.accept()

    def get_data(self) -> Dict:
        contacts = ", ".join(
            [line.strip() for line in self.phone_edit.toPlainText().splitlines() if line.strip()]
        )
        return {
            "gstin": self.gstin_edit.text().strip().upper(),
            "legal_name": self.legal_edit.text().strip() or "N/A",
            "trade_name": self.trade_edit.text().strip() or "N/A",
            "effective_date": self.date_edit.text().strip() or "N/A",
            "constitution": self.const_edit.text().strip() or "N/A",
            "status": self.status_edit.text().strip() or "N/A",
            "admin_office": self.admin_edit.text().strip() or "N/A",
            "principal_address": self.addr_edit.text().strip() or "N/A",
            "core_activity": self.activity_edit.text().strip() or "N/A",
            "phone_no": contacts,
            "email": self.email_edit.text().strip(),
            "pincode": self.pincode_edit.text().strip(),
            "district": self.district_edit.text().strip(),
            "state": self.state_edit.text().strip(),
            "source_file": self.source_edit.text().strip(),
        }


class PasteGSTDialog(QDialog):
    """Quick dialog to paste multiple GSTINs."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Paste GSTINs")
        self.setMinimumSize(420, 320)
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Paste GSTIN numbers below (one per line or any text):"))
        self.text_area = QPlainTextEdit()
        layout.addWidget(self.text_area)
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def get_gstins(self) -> List[str]:
        raw = self.text_area.toPlainText()
        found = [m.group(0).upper() for m in GSTIN_REGEX.finditer(raw)]
        # Preserve order, deduplicate
        return list(dict.fromkeys(found))


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("GST AutoPilot Pro — SQLite & Bulk Excel Edition")
        self.resize(1280, 780)

        self.db = GSTDatabase(DB_FILE)
        self._auto_migrate_legacy_csv()
        self.db.backfill_address_parts()

        self.scanned_items: List[ScannedGSTItem] = []
        self.scan_worker: Optional[ExcelScanWorker] = None
        self.fetch_worker: Optional[GSTFetchWorker] = None
        self.pin_worker: Optional[PinLookupWorker] = None
        self.fetch_queue: List[Tuple[str, str]] = []  # (gstin, source_file)
        self.column_filters: Dict[str, Set[str]] = {}
        self.last_print_columns: Optional[List[str]] = None
        self.current_page: int = 1
        self.page_size: int = 200  # Fast default page size; user can switch to 500/1000/All

        self._build_ui()
        self.refresh_main_table()

    def _auto_migrate_legacy_csv(self) -> None:
        """If DB is empty and legacy gst_output.csv exists, import valid records automatically."""
        if self.db.count_records() == 0:
            for candidate in [
                os.path.join(BASE_DIR, "gst_output.csv"),
                os.path.join(BASE_DIR, "dist", "gst_output.csv"),
            ]:
                if os.path.exists(candidate):
                    self.db.import_from_csv(candidate)
                    break

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(10, 10, 10, 10)

        # Header Banner
        header = QFrame()
        header.setStyleSheet(
            "background-color: #1f4e78; border-radius: 6px; padding: 8px 14px;"
        )
        h_layout = QHBoxLayout(header)
        title_lbl = QLabel("GST AutoPilot Pro")
        title_lbl.setStyleSheet("color: white; font-size: 18px; font-weight: bold;")
        sub_lbl = QLabel("SQLite Database  •  Bulk Excel 15-Char GST Scanner  •  Portal Fetcher")
        sub_lbl.setStyleSheet("color: #cbd5e0; font-size: 12px;")
        h_layout.addWidget(title_lbl)
        h_layout.addStretch()
        h_layout.addWidget(sub_lbl)
        root_layout.addWidget(header)

        # Tabs
        self.tabs = QTabWidget()
        root_layout.addWidget(self.tabs)

        self._build_main_db_tab()
        self._build_excel_scanner_tab()
        self._build_fetcher_tab()

    # =========================================================================
    # TAB 1: MAIN DATA PANEL (SQLite)
    # =========================================================================
    def _build_main_db_tab(self) -> None:
        tab = QWidget()
        layout = QVBoxLayout(tab)

        # Search & Filter bar
        filter_bar = QHBoxLayout()
        filter_bar.addWidget(QLabel("🔍 Search:"))
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Search GSTIN, Legal Name, Trade Name, Address, Activity...")
        self.search_input.textChanged.connect(self.refresh_main_table)
        filter_bar.addWidget(self.search_input, stretch=3)

        filter_bar.addWidget(QLabel("Status:"))
        self.status_filter_cb = QComboBox()
        self.status_filter_cb.setMinimumWidth(140)
        self.status_filter_cb.currentIndexChanged.connect(self.refresh_main_table)
        filter_bar.addWidget(self.status_filter_cb)

        filter_bar.addWidget(QLabel("Constitution:"))
        self.const_filter_cb = QComboBox()
        self.const_filter_cb.setMinimumWidth(140)
        self.const_filter_cb.currentIndexChanged.connect(self.refresh_main_table)
        filter_bar.addWidget(self.const_filter_cb)

        reset_btn = QPushButton("Reset Filters")
        reset_btn.setObjectName("btnSecondary")
        reset_btn.clicked.connect(self._reset_filters)
        filter_bar.addWidget(reset_btn)
        layout.addLayout(filter_bar)

        # Action Toolbar
        action_bar = QHBoxLayout()
        add_btn = QPushButton("➕ Add Record")
        add_btn.setObjectName("btnSuccess")
        add_btn.clicked.connect(self._add_record_dialog)

        edit_btn = QPushButton("✏️ Edit Selected")
        edit_btn.clicked.connect(self._edit_selected_record)

        del_btn = QPushButton("🗑️ Delete Selected")
        del_btn.setObjectName("btnDanger")
        del_btn.clicked.connect(self._delete_selected_records)

        print_btn = QPushButton("🖨️ Print / PDF")
        print_btn.setObjectName("btnWarning")
        print_btn.clicked.connect(self._print_records)

        export_btn = QPushButton("📤 Export Excel")
        export_btn.clicked.connect(self._export_to_excel)

        import_csv_btn = QPushButton("📥 Import CSV")
        import_csv_btn.setObjectName("btnSecondary")
        import_csv_btn.clicked.connect(self._import_csv_to_db)

        self.pin_api_btn = QPushButton("📍 Fill District/State (PIN API)")
        self.pin_api_btn.clicked.connect(self._fill_missing_locations_via_api)

        contact_finder_btn = QPushButton("📞 Auto Find Contacts")
        contact_finder_btn.setObjectName("btnSuccess")
        contact_finder_btn.clicked.connect(self._open_contact_finder)

        refresh_btn = QPushButton("🔄 Refresh")
        refresh_btn.setObjectName("btnSecondary")
        refresh_btn.clicked.connect(self.refresh_main_table)

        self.db_stats_label = QLabel("Total Records: 0")
        self.db_stats_label.setStyleSheet("font-weight: bold; color: #1f4e78; font-size: 13px;")

        for w in [add_btn, edit_btn, del_btn, print_btn, export_btn, import_csv_btn, self.pin_api_btn, contact_finder_btn, refresh_btn]:
            action_bar.addWidget(w)
        action_bar.addStretch()
        action_bar.addWidget(self.db_stats_label)
        layout.addLayout(action_bar)

        # Hint + Selection Mode + Pagination Bar
        ctrl2_bar = QHBoxLayout()
        hint_lbl = QLabel("💡 Heading click = Excel Filter/Sort | Double-click = Edit")
        hint_lbl.setStyleSheet("color: #4a5568; font-size: 11px;")
        ctrl2_bar.addWidget(hint_lbl)
        ctrl2_bar.addStretch()

        ctrl2_bar.addWidget(QLabel("Select Mode:"))
        self.sel_mode_cb = QComboBox()
        self.sel_mode_cb.addItems(["Cells (Row / Col)", "Full Rows"])
        self.sel_mode_cb.currentIndexChanged.connect(self._on_selection_mode_changed)
        ctrl2_bar.addWidget(self.sel_mode_cb)

        ctrl2_bar.addWidget(QLabel("Rows/Page:"))
        self.page_size_cb = QComboBox()
        self.page_size_cb.addItems(["200", "500", "1000", "All"])
        self.page_size_cb.currentTextChanged.connect(self._on_page_size_changed)
        ctrl2_bar.addWidget(self.page_size_cb)

        self.prev_page_btn = QPushButton("◀ Prev")
        self.prev_page_btn.setObjectName("btnSecondary")
        self.prev_page_btn.clicked.connect(self._prev_page)
        self.page_lbl = QLabel("Page 1 / 1")
        self.page_lbl.setStyleSheet("font-weight: bold; color: #1f4e78;")
        self.next_page_btn = QPushButton("Next ▶")
        self.next_page_btn.setObjectName("btnSecondary")
        self.next_page_btn.clicked.connect(self._next_page)

        ctrl2_bar.addWidget(self.prev_page_btn)
        ctrl2_bar.addWidget(self.page_lbl)
        ctrl2_bar.addWidget(self.next_page_btn)
        layout.addLayout(ctrl2_bar)

        # Main Table
        self.db_columns = [
            ("id", "ID"),
            ("gstin", "GSTIN"),
            ("legal_name", "Legal Name"),
            ("trade_name", "Trade Name"),
            ("phone_no", "Contact No"),
            ("email", "Email"),
            ("pincode", "Pin Code"),
            ("district", "District"),
            ("state", "State"),
            ("effective_date", "Effective Date"),
            ("constitution", "Constitution"),
            ("status", "Status"),
            ("admin_office", "Admin Office"),
            ("principal_address", "Principal Address"),
            ("core_activity", "Core Activity"),
            ("source_file", "Source"),
            ("updated_at", "Updated At"),
        ]
        self.db_table = QTableWidget(0, len(self.db_columns))
        self.db_table.setHorizontalHeaderLabels([col[1] for col in self.db_columns])
        self.db_table.setAlternatingRowColors(True)
        self.db_table.setWordWrap(True)
        self.db_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.db_table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.db_table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.db_table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.db_table.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.db_table.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.db_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.db_table.setSortingEnabled(False)
        self.db_table.doubleClicked.connect(self._edit_selected_record)
        self.db_table.setColumnHidden(0, True)  # Hide internal ID column
        self.db_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.db_table.horizontalHeader().setStretchLastSection(True)
        self.db_table.horizontalHeader().sectionClicked.connect(self._on_header_clicked)
        self.db_table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.db_table.verticalHeader().setMinimumSectionSize(38)

        col_widths = {
            "gstin": 150,
            "legal_name": 180,
            "trade_name": 180,
            "phone_no": 135,
            "email": 165,
            "pincode": 85,
            "district": 125,
            "state": 140,
            "effective_date": 105,
            "constitution": 145,
            "status": 120,
            "admin_office": 240,
            "principal_address": 265,
            "core_activity": 175,
            "source_file": 125,
            "updated_at": 140,
        }
        for c_idx, (key, _) in enumerate(self.db_columns):
            if key in col_widths:
                self.db_table.setColumnWidth(c_idx, col_widths[key])

        layout.addWidget(self.db_table)

        self.tabs.addTab(tab, "📊 Main Data Panel (SQLite)")

    def _populate_filter_dropdowns(self) -> None:
        cur_status = self.status_filter_cb.currentText() or "All"
        cur_const = self.const_filter_cb.currentText() or "All"
        statuses, consts = self.db.get_distinct_filters()

        self.status_filter_cb.blockSignals(True)
        self.status_filter_cb.clear()
        self.status_filter_cb.addItem("All")
        self.status_filter_cb.addItems(statuses)
        idx = self.status_filter_cb.findText(cur_status)
        self.status_filter_cb.setCurrentIndex(idx if idx >= 0 else 0)
        self.status_filter_cb.blockSignals(False)

        self.const_filter_cb.blockSignals(True)
        self.const_filter_cb.clear()
        self.const_filter_cb.addItem("All")
        self.const_filter_cb.addItems(consts)
        idx = self.const_filter_cb.findText(cur_const)
        self.const_filter_cb.setCurrentIndex(idx if idx >= 0 else 0)
        self.const_filter_cb.blockSignals(False)

    def _reset_filters(self) -> None:
        self.search_input.clear()
        self.status_filter_cb.setCurrentIndex(0)
        self.const_filter_cb.setCurrentIndex(0)
        self.column_filters.clear()
        self.refresh_main_table()

    def _get_filtered_records(self) -> List[Dict]:
        records = self.db.get_all_records(
            search_text=self.search_input.text(),
            status_filter=self.status_filter_cb.currentText(),
            constitution_filter=self.const_filter_cb.currentText(),
        )
        if not self.column_filters:
            return records
        filtered = []
        for rec in records:
            ok = True
            for col_key, allowed in self.column_filters.items():
                val = str(rec.get(col_key, "") or "").strip()
                if val not in allowed:
                    ok = False
                    break
            if ok:
                filtered.append(rec)
        return filtered

    def _on_header_clicked(self, col_idx: int) -> None:
        if col_idx <= 0 or col_idx >= len(self.db_columns):
            return
        col_key, col_label = self.db_columns[col_idx]

        # Gather values from base search/dropdown records (excluding this column's own filter)
        base_records = self.db.get_all_records(
            search_text=self.search_input.text(),
            status_filter=self.status_filter_cb.currentText(),
            constitution_filter=self.const_filter_cb.currentText(),
        )
        all_values = [str(r.get(col_key, "") or "").strip() for r in base_records]

        popup = ExcelHeaderFilterPopup(
            self,
            col_label,
            all_values,
            self.column_filters.get(col_key),
        )
        header = self.db_table.horizontalHeader()
        x = header.sectionViewportPosition(col_idx)
        pos = header.viewport().mapToGlobal(QPoint(x, header.height()))
        popup.move(pos)

        if popup.exec() == QDialog.DialogCode.Accepted:
            if popup.result_action == "sort_asc":
                self.db_table.sortItems(col_idx, Qt.SortOrder.AscendingOrder)
                self.db_table.resizeRowsToContents()
            elif popup.result_action == "sort_desc":
                self.db_table.sortItems(col_idx, Qt.SortOrder.DescendingOrder)
                self.db_table.resizeRowsToContents()
            elif popup.result_action == "clear":
                self.column_filters.pop(col_key, None)
                self.refresh_main_table()
            elif popup.result_action == "apply":
                if popup.selected_values is None:
                    self.column_filters.pop(col_key, None)
                else:
                    self.column_filters[col_key] = popup.selected_values
                self.refresh_main_table()

    def _fill_missing_locations_via_api(self) -> None:
        missing = self.db.get_records_missing_location()
        if not missing:
            QMessageBox.information(
                self,
                "All Complete",
                "Sabhi 6-digit Pin Code wale records me District aur State pehle se bhare hue hain!",
            )
            return

        self.pin_api_btn.setEnabled(False)
        self.pin_api_btn.setText(f"⏳ Fetching {len(missing)}...")
        self.pin_worker = PinLookupWorker(DB_FILE)
        self.pin_worker.progress_signal.connect(
            lambda c, t: self.pin_api_btn.setText(f"⏳ {c}/{t}")
        )
        self.pin_worker.finished_signal.connect(self._on_pin_lookup_finished)
        self.pin_worker.start()

    def _on_pin_lookup_finished(self, updated: int) -> None:
        self.pin_api_btn.setEnabled(True)
        self.pin_api_btn.setText("📍 Fill District/State (PIN API)")
        self.refresh_main_table()
        QMessageBox.information(
            self,
            "PIN API Complete",
            f"Free India Post PIN API se {updated} record(s) ka District/State update kar diya gaya!",
        )

    def _open_contact_finder(self) -> None:
        all_visible = self._get_filtered_records()
        selected_ids = set(self._get_selected_record_ids())
        selected_recs = [r for r in all_visible if r["id"] in selected_ids]
        missing_recs = [r for r in all_visible if not (r.get("phone_no") or "").strip()]
        dlg = AutoContactFinderDialog(self, selected_recs, missing_recs, self.refresh_main_table)
        dlg.exec()

    def _on_selection_mode_changed(self, idx: int) -> None:
        if idx == 0:
            self.db_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        else:
            self.db_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)

    def _on_page_size_changed(self, text: str) -> None:
        self.page_size = 0 if text == "All" else int(text)
        self.current_page = 1
        self.refresh_main_table()

    def _prev_page(self) -> None:
        if self.current_page > 1:
            self.current_page -= 1
            self.refresh_main_table()

    def _next_page(self) -> None:
        self.current_page += 1
        self.refresh_main_table()

    def refresh_main_table(self) -> None:
        self._populate_filter_dropdowns()
        records = self._get_filtered_records()
        total_filtered = len(records)
        total_in_db = self.db.count_records()

        # Pagination slicing so UI stays fast even with thousands of rows
        if self.page_size > 0:
            total_pages = max(1, (total_filtered + self.page_size - 1) // self.page_size)
            if self.current_page > total_pages:
                self.current_page = total_pages
            start = (self.current_page - 1) * self.page_size
            end = start + self.page_size
            page_records = records[start:end]
        else:
            total_pages = 1
            self.current_page = 1
            page_records = records

        self.page_lbl.setText(f"Page {self.current_page} / {total_pages}")
        self.prev_page_btn.setEnabled(self.current_page > 1)
        self.next_page_btn.setEnabled(self.current_page < total_pages)

        # Update headers with Excel-style filter indicator
        headers = []
        for key, label in self.db_columns:
            if key == "id":
                headers.append(label)
            elif key in self.column_filters:
                headers.append(f"{label} ▼ [Filtered]")
            else:
                headers.append(f"{label} ▼")

        self.db_table.setUpdatesEnabled(False)
        try:
            self.db_table.setHorizontalHeaderLabels(headers)
            self.db_table.setRowCount(len(page_records))

            for r_idx, rec in enumerate(page_records):
                for c_idx, (key, _) in enumerate(self.db_columns):
                    val = str(rec.get(key, "") or "")
                    item = QTableWidgetItem(val)
                    if key == "gstin":
                        font = QFont()
                        font.setBold(True)
                        item.setFont(font)
                    elif key == "status":
                        low = val.lower()
                        if "invalid" in low or "error" in low or "timeout" in low:
                            item.setForeground(QColor("#c53030"))
                        elif "active" in low or "gstin" in low:
                            item.setForeground(QColor("#2f855a"))
                    self.db_table.setItem(r_idx, c_idx, item)
        finally:
            self.db_table.setUpdatesEnabled(True)

        self.db_stats_label.setText(
            f"Showing: {len(page_records)} of {total_filtered} (Total DB: {total_in_db})"
        )

        # Keep Excel scanner & Fetch queue duplicate highlights in sync
        self._refresh_scanner_duplicate_highlights()
        self._refresh_fetch_queue_table()

    def _get_selected_record_ids(self) -> List[int]:
        rows = sorted({idx.row() for idx in self.db_table.selectedIndexes()})
        ids = []
        for r in rows:
            id_item = self.db_table.item(r, 0)
            if id_item and id_item.text().isdigit():
                ids.append(int(id_item.text()))
        return ids

    def _add_record_dialog(self) -> None:
        dlg = RecordEditDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            data = dlg.get_data()
            self.db.upsert_record(data)
            self.refresh_main_table()

    def _edit_selected_record(self) -> None:
        indexes = self.db_table.selectedIndexes()
        if not indexes:
            QMessageBox.information(self, "Select Row", "Please select a cell or row to edit.")
            return
        row = indexes[0].row()
        rec = {
            key: (self.db_table.item(row, idx).text() if self.db_table.item(row, idx) else "")
            for idx, (key, _) in enumerate(self.db_columns)
        }
        dlg = RecordEditDialog(self, rec)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            updated = dlg.get_data()
            self.db.update_record(int(rec["id"]), updated)
            self.refresh_main_table()

    def _delete_selected_records(self) -> None:
        ids = self._get_selected_record_ids()
        if not ids:
            QMessageBox.information(self, "Select Rows", "Please select one or more rows to delete.")
            return
        reply = QMessageBox.question(
            self,
            "Confirm Delete",
            f"Are you sure you want to permanently delete {len(ids)} selected record(s) from SQLite?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.db.delete_records(ids)
            self.refresh_main_table()

    def _import_csv_to_db(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Import CSV to SQLite", "", "CSV Files (*.csv);;All Files (*)"
        )
        if not path:
            return
        imported, skipped = self.db.import_from_csv(path)
        self.refresh_main_table()
        QMessageBox.information(
            self,
            "Import Complete",
            f"Imported/Updated: {imported} valid 15-char GSTIN records.\nSkipped invalid rows: {skipped}",
        )

    def _export_to_excel(self) -> None:
        records = self._get_filtered_records()
        if not records:
            QMessageBox.information(self, "No Data", "No records to export.")
            return

        path, _ = QFileDialog.getSaveFileName(
            self, "Export Filtered Records", "gst_records_export.xlsx", "Excel Files (*.xlsx)"
        )
        if not path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "GST Records"
        headers = [col[1] for col in self.db_columns[1:]]
        ws.append(headers)
        for rec in records:
            ws.append([rec.get(col[0], "") for col in self.db_columns[1:]])
        wb.save(path)
        QMessageBox.information(self, "Exported", f"Saved {len(records)} records to:\n{path}")

    def _print_records(self) -> None:
        records = self._get_filtered_records()
        if not records:
            QMessageBox.information(self, "No Data", "No records to print.")
            return

        col_dlg = PrintColumnsDialog(self, self.db_columns[1:], self.last_print_columns)
        if col_dlg.exec() != QDialog.DialogCode.Accepted:
            return

        chosen_cols = col_dlg.get_selected_columns()
        self.last_print_columns = [k for k, _ in chosen_cols]

        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        preview = QPrintPreviewDialog(printer, self)
        preview.setWindowTitle("Print Preview — GST AutoPilot Pro")

        def render_preview(p: QPrinter) -> None:
            now_str = datetime.now().strftime("%d-%m-%Y %H:%M")
            th_html = "<th>#</th>" + "".join(
                f"<th>{html.escape(label)}</th>" for _, label in chosen_cols
            )
            rows_html = []
            for idx, r in enumerate(records, 1):
                bg = "#ffffff" if idx % 2 == 1 else "#f5f7fa"
                cells = f"<td>{idx}</td>"
                for key, _ in chosen_cols:
                    val = html.escape(str(r.get(key, "") or ""))
                    if key == "gstin":
                        cells += f"<td><b>{val}</b></td>"
                    else:
                        cells += f"<td>{val}</td>"
                rows_html.append(f"<tr style='background:{bg};'>{cells}</tr>")

            doc_html = f"""
            <html>
            <head>
            <style>
                body {{ font-family: Arial, sans-serif; font-size: 9pt; color: #111827; }}
                h2 {{ color: #1f4e78; margin-bottom: 4px; }}
                p {{ color: #555; margin-top: 0; font-size: 8.5pt; }}
                table {{ width: 100%; border-collapse: collapse; margin-top: 8px; }}
                th {{ background-color: #1f4e78; color: white; padding: 5px; text-align: left; font-size: 8.5pt; }}
                td {{ border: 1px solid #ccc; padding: 4px; vertical-align: top; font-size: 8pt; word-wrap: break-word; }}
            </style>
            </head>
            <body>
                <h2>GST AutoPilot Pro — Data Report</h2>
                <p>Generated: {now_str} &nbsp;|&nbsp; Total Records: {len(records)}</p>
                <table>
                    <thead>
                        <tr>{th_html}</tr>
                    </thead>
                    <tbody>
                        {''.join(rows_html)}
                    </tbody>
                </table>
            </body>
            </html>
            """
            doc = QTextDocument()
            doc.setHtml(doc_html)
            doc.print(p)

        preview.paintRequested.connect(render_preview)
        preview.exec()

    # =========================================================================
    # TAB 2: BULK EXCEL SCANNER
    # =========================================================================
    def _build_excel_scanner_tab(self) -> None:
        tab = QWidget()
        layout = QVBoxLayout(tab)

        top_bar = QHBoxLayout()
        self.choose_excel_btn = QPushButton("📂 Choose Excel Files (Bulk)")
        self.choose_excel_btn.clicked.connect(self._choose_excel_files)

        self.scan_excel_btn = QPushButton("🔍 Scan All Sheets & Cells")
        self.scan_excel_btn.setObjectName("btnSuccess")
        self.scan_excel_btn.setEnabled(False)
        self.scan_excel_btn.clicked.connect(self._start_excel_scan)

        self.selected_files_lbl = QLabel("No Excel files selected")
        self.selected_files_lbl.setStyleSheet("color: #4a5568; font-weight: bold;")

        top_bar.addWidget(self.choose_excel_btn)
        top_bar.addWidget(self.scan_excel_btn)
        top_bar.addWidget(self.selected_files_lbl, stretch=1)
        layout.addLayout(top_bar)

        # Progress & Stats
        prog_bar_row = QHBoxLayout()
        self.scan_progress = QProgressBar()
        self.scan_progress.setValue(0)
        self.scan_status_lbl = QLabel("Ready")
        prog_bar_row.addWidget(self.scan_progress, stretch=2)
        prog_bar_row.addWidget(self.scan_status_lbl, stretch=1)
        layout.addLayout(prog_bar_row)

        # Legend & Bulk Selection Buttons
        sel_bar = QHBoxLayout()
        sel_new_btn = QPushButton("☑️ Select All NEW")
        sel_new_btn.clicked.connect(self._select_all_new_scanned)

        desel_btn = QPushButton("☐ Deselect All")
        desel_btn.setObjectName("btnSecondary")
        desel_btn.clicked.connect(self._deselect_all_scanned)

        send_fetch_btn = QPushButton("🚀 Send Selected to GST Fetcher")
        send_fetch_btn.setObjectName("btnSuccess")
        send_fetch_btn.clicked.connect(self._send_scanned_to_fetcher)

        self.scan_summary_lbl = QLabel("Found: 0  |  New: 0  |  Already in Main DB (RED): 0")
        self.scan_summary_lbl.setStyleSheet("font-weight: bold; color: #2d3748;")

        sel_bar.addWidget(sel_new_btn)
        sel_bar.addWidget(desel_btn)
        sel_bar.addWidget(send_fetch_btn)
        sel_bar.addStretch()
        sel_bar.addWidget(self.scan_summary_lbl)
        layout.addLayout(sel_bar)

        # Scanned Results Table
        self.scan_table = QTableWidget(0, 7)
        self.scan_table.setHorizontalHeaderLabels(
            ["Select", "GSTIN (15-Char)", "Main DB Status", "Source File", "Sheet Name", "Cell", "Occurrences"]
        )
        self.scan_table.setAlternatingRowColors(False)
        self.scan_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.scan_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.scan_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.scan_table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.scan_table)

        self.selected_excel_paths: List[str] = []
        self.tabs.addTab(tab, "📑 Bulk Excel Scanner")

    def _choose_excel_files(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "Select Excel Files in Bulk",
            "",
            "Excel & CSV Files (*.xlsx *.xlsm *.xls *.csv);;All Files (*)",
        )
        if not paths:
            return
        self.selected_excel_paths = paths
        self.selected_files_lbl.setText(f"{len(paths)} file(s) selected")
        self.scan_excel_btn.setEnabled(True)

    def _start_excel_scan(self) -> None:
        if not self.selected_excel_paths:
            return
        self.choose_excel_btn.setEnabled(False)
        self.scan_excel_btn.setEnabled(False)
        self.scan_progress.setValue(0)
        self.scan_status_lbl.setText("Starting scan...")

        existing = self.db.get_all_gstins()
        self.scan_worker = ExcelScanWorker(self.selected_excel_paths, existing)
        self.scan_worker.progress_signal.connect(self._on_scan_progress)
        self.scan_worker.finished_signal.connect(self._on_scan_finished)
        self.scan_worker.start()

    def _on_scan_progress(self, current: int, total: int, message: str) -> None:
        if total > 0:
            self.scan_progress.setValue(int((current / total) * 100))
        self.scan_status_lbl.setText(message)

    def _on_scan_finished(self, items: List[ScannedGSTItem]) -> None:
        self.scanned_items = items
        self.choose_excel_btn.setEnabled(True)
        self.scan_excel_btn.setEnabled(True)
        self.scan_progress.setValue(100)
        self.scan_status_lbl.setText(f"Scan complete ({len(items)} unique 15-char GSTINs found)")
        self._populate_scan_table()

    def _populate_scan_table(self) -> None:
        existing = self.db.get_all_gstins()
        self.scan_table.setRowCount(len(self.scanned_items))
        dup_count = 0
        new_count = 0

        red_bg = QColor("#fadbd8")
        red_fg = QColor("#922b21")
        green_bg = QColor("#eafaf1")
        green_fg = QColor("#1e8449")

        for r_idx, item in enumerate(self.scanned_items):
            item.already_exists = item.gstin in existing
            if item.already_exists:
                dup_count += 1
            else:
                new_count += 1

            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            chk.setCheckState(Qt.CheckState.Unchecked if item.already_exists else Qt.CheckState.Checked)

            status_text = "ALREADY IN MAIN DB" if item.already_exists else "NEW"
            row_items = [
                chk,
                QTableWidgetItem(item.gstin),
                QTableWidgetItem(status_text),
                QTableWidgetItem(item.file_name),
                QTableWidgetItem(item.sheet_name),
                QTableWidgetItem(item.cell_ref),
                QTableWidgetItem(str(item.occurrences)),
            ]

            for c_idx, cell_item in enumerate(row_items):
                if item.already_exists:
                    cell_item.setBackground(red_bg)
                    cell_item.setForeground(red_fg)
                    if c_idx in (1, 2):
                        f = QFont()
                        f.setBold(True)
                        cell_item.setFont(f)
                else:
                    if c_idx == 2:
                        cell_item.setBackground(green_bg)
                        cell_item.setForeground(green_fg)
                        f = QFont()
                        f.setBold(True)
                        cell_item.setFont(f)
                    elif c_idx == 1:
                        f = QFont()
                        f.setBold(True)
                        cell_item.setFont(f)
                self.scan_table.setItem(r_idx, c_idx, cell_item)

        self.scan_table.resizeColumnsToContents()
        self.scan_summary_lbl.setText(
            f"Found: {len(self.scanned_items)}  |  New: {new_count}  |  Already in Main DB (RED): {dup_count}"
        )

    def _refresh_scanner_duplicate_highlights(self) -> None:
        if hasattr(self, "scanned_items") and self.scanned_items:
            self._populate_scan_table()

    def _select_all_new_scanned(self) -> None:
        for r in range(self.scan_table.rowCount()):
            chk = self.scan_table.item(r, 0)
            status = self.scan_table.item(r, 2)
            if chk and status:
                chk.setCheckState(
                    Qt.CheckState.Checked if status.text() == "NEW" else Qt.CheckState.Unchecked
                )

    def _deselect_all_scanned(self) -> None:
        for r in range(self.scan_table.rowCount()):
            chk = self.scan_table.item(r, 0)
            if chk:
                chk.setCheckState(Qt.CheckState.Unchecked)

    def _send_scanned_to_fetcher(self) -> None:
        selected: List[Tuple[str, str]] = []
        for r in range(self.scan_table.rowCount()):
            chk = self.scan_table.item(r, 0)
            if chk and chk.checkState() == Qt.CheckState.Checked:
                gstin = self.scan_table.item(r, 1).text()
                src = self.scan_table.item(r, 3).text()
                selected.append((gstin, src))

        if not selected:
            QMessageBox.information(self, "Nothing Selected", "Please check at least one GSTIN to fetch.")
            return

        self.fetch_queue = selected
        self._refresh_fetch_queue_table()
        self.tabs.setCurrentIndex(2)

    # =========================================================================
    # TAB 3: GST PORTAL FETCHER (AUTO-PILOT)
    # =========================================================================
    def _build_fetcher_tab(self) -> None:
        tab = QWidget()
        layout = QVBoxLayout(tab)

        ctrl_bar = QHBoxLayout()
        import_btn = QPushButton("📂 Import CSV / TXT")
        import_btn.clicked.connect(self._import_queue_file)

        paste_btn = QPushButton("📋 Paste GSTINs")
        paste_btn.setObjectName("btnSecondary")
        paste_btn.clicked.connect(self._paste_gstins_to_queue)

        clear_btn = QPushButton("🧹 Clear Queue")
        clear_btn.setObjectName("btnSecondary")
        clear_btn.clicked.connect(self._clear_fetch_queue)

        self.skip_existing_chk = QCheckBox("Skip GSTINs already in Main DB (RED)")
        self.skip_existing_chk.setChecked(True)

        self.start_fetch_btn = QPushButton("🚀 Start Portal Fetch")
        self.start_fetch_btn.setObjectName("btnSuccess")
        self.start_fetch_btn.clicked.connect(self._start_fetching)

        self.stop_fetch_btn = QPushButton("⏹ Stop")
        self.stop_fetch_btn.setObjectName("btnDanger")
        self.stop_fetch_btn.setEnabled(False)
        self.stop_fetch_btn.clicked.connect(self._stop_fetching)

        for w in [import_btn, paste_btn, clear_btn, self.skip_existing_chk]:
            ctrl_bar.addWidget(w)
        ctrl_bar.addStretch()
        ctrl_bar.addWidget(self.start_fetch_btn)
        ctrl_bar.addWidget(self.stop_fetch_btn)
        layout.addLayout(ctrl_bar)

        # Progress bar
        self.fetch_progress = QProgressBar()
        self.fetch_progress.setValue(0)
        layout.addWidget(self.fetch_progress)

        # Split area: Queue Table + Log
        self.queue_table = QTableWidget(0, 3)
        self.queue_table.setHorizontalHeaderLabels(["GSTIN", "Source", "Main DB Status"])
        self.queue_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.queue_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.queue_table, stretch=2)

        layout.addWidget(QLabel("Execution Log:"))
        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setStyleSheet("background-color: #1a202c; color: #e2e8f0; font-family: Consolas;")
        layout.addWidget(self.log_box, stretch=1)

        self.tabs.addTab(tab, "🚀 GST Portal Fetcher")

    def _refresh_fetch_queue_table(self) -> None:
        if not hasattr(self, "queue_table"):
            return
        existing = self.db.get_all_gstins()
        self.queue_table.setRowCount(len(self.fetch_queue))
        red_bg = QColor("#fadbd8")
        red_fg = QColor("#922b21")

        for r_idx, (gstin, src) in enumerate(self.fetch_queue):
            is_dup = gstin in existing
            items = [
                QTableWidgetItem(gstin),
                QTableWidgetItem(src),
                QTableWidgetItem("ALREADY IN DB" if is_dup else "NEW"),
            ]
            for it in items:
                if is_dup:
                    it.setBackground(red_bg)
                    it.setForeground(red_fg)
                self.queue_table.setItem(r_idx, items.index(it), it)

    def _import_queue_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Import GSTIN List", "", "CSV / Text Files (*.csv *.txt);;All Files (*)"
        )
        if not path:
            return
        fname = os.path.basename(path)
        loaded: List[Tuple[str, str]] = []
        seen = set()
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            if path.lower().endswith(".csv"):
                for row in csv.reader(f):
                    for cell in row:
                        for m in GSTIN_REGEX.finditer(cell):
                            g = m.group(0).upper()
                            if g not in seen:
                                seen.add(g)
                                loaded.append((g, fname))
            else:
                for line in f:
                    for m in GSTIN_REGEX.finditer(line):
                        g = m.group(0).upper()
                        if g not in seen:
                            seen.add(g)
                            loaded.append((g, fname))
        self.fetch_queue = loaded
        self._refresh_fetch_queue_table()
        self.log_box.appendPlainText(f"✅ Loaded {len(loaded)} valid 15-char GSTINs from {fname}")

    def _paste_gstins_to_queue(self) -> None:
        dlg = PasteGSTDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            gstins = dlg.get_gstins()
            self.fetch_queue = [(g, "Manual Paste") for g in gstins]
            self._refresh_fetch_queue_table()
            self.log_box.appendPlainText(f"✅ Added {len(gstins)} GSTINs to queue.")

    def _clear_fetch_queue(self) -> None:
        self.fetch_queue = []
        self._refresh_fetch_queue_table()

    def _start_fetching(self) -> None:
        if not self.fetch_queue:
            QMessageBox.information(self, "Empty Queue", "Please load or send GSTINs to the queue first.")
            return

        existing = self.db.get_all_gstins()
        if self.skip_existing_chk.isChecked():
            to_fetch = [(g, s) for g, s in self.fetch_queue if g not in existing]
        else:
            to_fetch = list(self.fetch_queue)

        if not to_fetch:
            QMessageBox.information(
                self,
                "All Already Saved",
                "All queued GSTINs already exist in the Main Data Panel! Uncheck 'Skip' if you want to re-fetch them.",
            )
            return

        self.start_fetch_btn.setEnabled(False)
        self.stop_fetch_btn.setEnabled(True)
        self.fetch_progress.setValue(0)
        self.log_box.appendPlainText(f"🚀 Starting portal fetch for {len(to_fetch)} GSTIN(s)...")

        self.fetch_worker = GSTFetchWorker(to_fetch, DB_FILE)
        self.fetch_worker.log_signal.connect(self.log_box.appendPlainText)
        self.fetch_worker.progress_signal.connect(self._on_fetch_progress)
        self.fetch_worker.record_saved_signal.connect(lambda _: self.refresh_main_table())
        self.fetch_worker.finished_signal.connect(self._on_fetch_finished)
        self.fetch_worker.start()

    def _stop_fetching(self) -> None:
        if self.fetch_worker:
            self.fetch_worker.stop()
            self.stop_fetch_btn.setEnabled(False)

    def _on_fetch_progress(self, current: int, total: int, gstin: str) -> None:
        if total > 0:
            self.fetch_progress.setValue(int(((current - 1) / total) * 100))

    def _on_fetch_finished(self, saved_count: int, total_count: int) -> None:
        self.fetch_progress.setValue(100)
        self.start_fetch_btn.setEnabled(True)
        self.stop_fetch_btn.setEnabled(False)
        self.refresh_main_table()
        QMessageBox.information(
            self,
            "Fetch Complete",
            f"Processed {saved_count}/{total_count} GSTIN(s) and saved to SQLite database.",
        )


def main() -> None:
    app = QApplication(sys.argv)
    app.setStyleSheet(APP_STYLESHEET)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
