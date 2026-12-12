import os
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QDate, QLocale, Qt
from PySide6.QtGui import QFont, QIcon, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCalendarWidget,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSplitter,
    QStatusBar,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.docx_engine import FieldSpec, FormSummary, MaritimeFormEngine
from core.pdf_engine import export_pdf
from core.storage import (
    delete_draft,
    list_drafts,
    load_profile,
    load_workspace,
    resource_path,
    save_draft,
    save_profile,
    save_workspace,
)
from ui.custom_form_dialog import CustomFormDialog
from ui.profile_dialog import ShipProfileDialog


EN_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def fmt_dd_mmm_yy(dt: datetime) -> str:
    return f"{dt.day:02d}/{EN_MONTHS[dt.month - 1]}/{dt.year % 100:02d}"


def open_file_default(path: str) -> None:
    try:
        if sys.platform == "win32":
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


class DatePickerField(QWidget):
    """Text box + real Calendar popup + Today + Clear buttons formatted strictly as dd/MMM/yy."""

    def __init__(self, is_utc: bool = False, parent=None):
        super().__init__(parent)
        self.is_utc = is_utc
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(4)

        self.edit = QLineEdit()
        self.edit.setPlaceholderText("DD/MMM/YY")
        self.edit.setFixedWidth(135)

        btn_cal = QPushButton("Calendar")
        btn_cal.setMinimumWidth(86)
        btn_cal.setToolTip("Open Calendar Picker")
        btn_cal.clicked.connect(self._open_calendar)

        btn_today = QPushButton("Today")
        btn_today.setMinimumWidth(68)
        btn_today.clicked.connect(self.set_today)

        btn_clear = QPushButton("Clear")
        btn_clear.setMinimumWidth(64)
        btn_clear.clicked.connect(lambda: self.edit.setText(""))

        lay.addWidget(self.edit)
        lay.addWidget(btn_cal)
        lay.addWidget(btn_today)
        lay.addWidget(btn_clear)
        lay.addStretch(1)

    def _open_calendar(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("Select Date (dd/MMM/yy)")
        v = QVBoxLayout(dlg)
        cal = QCalendarWidget()
        cal.setLocale(QLocale(QLocale.Language.English, QLocale.Country.UnitedKingdom))
        cal.setGridVisible(True)
        now = datetime.now(timezone.utc) if self.is_utc else datetime.now()
        cal.setSelectedDate(QDate(now.year, now.month, now.day))
        v.addWidget(cal)

        def on_pick(qdate: QDate):
            dt = datetime(qdate.year(), qdate.month(), qdate.day())
            self.edit.setText(fmt_dd_mmm_yy(dt))
            dlg.accept()

        cal.clicked.connect(on_pick)
        btn_ok = QPushButton("Use Selected Date")
        btn_ok.clicked.connect(lambda: on_pick(cal.selectedDate()))
        v.addWidget(btn_ok)
        dlg.exec()

    def set_today(self) -> None:
        now = datetime.now(timezone.utc) if self.is_utc else datetime.now()
        self.edit.setText(fmt_dd_mmm_yy(now))

    def value(self) -> str:
        return self.edit.text().strip()

    def set_value(self, val: str) -> None:
        self.edit.setText(str(val or ""))


class TimePickerField(QWidget):
    """Editable HH:MM dropdown (00:00..23:30) + Now LT/UTC + Clear buttons."""

    def __init__(self, options: List[str], is_utc: bool = False, parent=None):
        super().__init__(parent)
        self.is_utc = is_utc
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(4)

        self.combo = QComboBox()
        self.combo.setEditable(True)
        self.combo.setFixedWidth(135)
        self.combo.setMinimumContentsLength(6)
        self.combo.addItem("")
        for opt in options:
            self.combo.addItem(opt)
        self.combo.setCurrentText("")
        if self.combo.lineEdit():
            self.combo.lineEdit().setPlaceholderText("HH:MM")
        self.combo.currentTextChanged.connect(self._keep_visible)

        btn_now = QPushButton("Now UTC" if is_utc else "Now LT")
        btn_now.setMinimumWidth(86)
        btn_now.clicked.connect(self.set_now)

        btn_clear = QPushButton("Clear")
        btn_clear.setMinimumWidth(64)
        btn_clear.clicked.connect(lambda: self.set_value(""))

        lay.addWidget(self.combo)
        lay.addWidget(btn_now)
        lay.addWidget(btn_clear)
        lay.addStretch(1)

    def _keep_visible(self) -> None:
        le = self.combo.lineEdit()
        if le is not None and not le.hasFocus():
            le.setCursorPosition(0)

    def set_now(self) -> None:
        now = datetime.now(timezone.utc) if self.is_utc else datetime.now()
        self.set_value(now.strftime("%H:%M"))

    def value(self) -> str:
        return self.combo.currentText().strip()

    def set_value(self, val: str) -> None:
        self.combo.setCurrentText(str(val or ""))
        le = self.combo.lineEdit()
        if le is not None:
            le.setCursorPosition(0)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Maritime LOP & NOR Manager — 68 Standardized Shipboard Forms")
        icon_path = resource_path(os.path.join("assets", "app_icon.ico"))
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.profile = load_profile()
        self.workspace = load_workspace()
        self.engine = MaritimeFormEngine()

        self.current_form: Optional[FormSummary] = None
        self.current_fields: List[FieldSpec] = []
        self.current_tables: List[Dict[str, Any]] = []
        self.field_widgets: Dict[str, Tuple[str, Any]] = {}
        self.table_widgets: Dict[str, QTableWidget] = {}
        self.active_draft_path: str = ""

        self._apply_stylesheet()
        self._build_ui()
        self._setup_shortcuts()
        self._restore_geometry()
        self._populate_tree()
        self._refresh_drafts_table()
        self._restore_last_session()

    def _setup_shortcuts(self) -> None:
        save_sc = QShortcut(QKeySequence.StandardKey.Save, self)
        save_sc.activated.connect(lambda: self._save_workspace(manual=True))

    def _apply_stylesheet(self) -> None:
        self.setStyleSheet("""
            QMainWindow { background-color: #F4F7FA; }
            QWidget { font-family: "Segoe UI", "Arial", sans-serif; font-size: 9.5pt; color: #1E293B; }
            QFrame#TopBar {
                background-color: #1B365D;
                border-bottom: 2px solid #0F2342;
            }
            QLabel#AppTitle {
                color: #FFFFFF;
                font-size: 13pt;
                font-weight: bold;
            }
            QLabel#AppSubtitle {
                color: #BFDBFE;
                font-size: 8.5pt;
            }
            QPushButton {
                background-color: #FFFFFF;
                color: #1B365D;
                border: 1px solid #CBD5E1;
                border-radius: 4px;
                padding: 5px 11px;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #EFF6FF;
                border-color: #2563EB;
            }
            QPushButton#SaveBtn {
                background-color: #15803D;
                color: #FFFFFF;
                border: 1px solid #166534;
            }
            QPushButton#SaveBtn:hover {
                background-color: #166534;
            }
            QPushButton#PrimaryBtn {
                background-color: #1D4ED8;
                color: #FFFFFF;
                border: 1px solid #1E40AF;
            }
            QPushButton#PrimaryBtn:hover {
                background-color: #1E40AF;
            }
            QPushButton#PdfBtn {
                background-color: #0F766E;
                color: #FFFFFF;
                border: 1px solid #115E59;
            }
            QPushButton#PdfBtn:hover {
                background-color: #115E59;
            }
            QPushButton#TopAction {
                background-color: #2C5282;
                color: #FFFFFF;
                border: 1px solid #4A6FA5;
            }
            QPushButton#TopAction:hover {
                background-color: #3B6998;
            }
            QPushButton#AddFormBtn {
                background-color: #15803D;
                color: #FFFFFF;
                border: 1px solid #166534;
            }
            QPushButton#AddFormBtn:hover {
                background-color: #166534;
            }
            QPushButton#DangerBtn {
                background-color: #FFFFFF;
                color: #B91C1C;
                border: 1px solid #FCA5A5;
            }
            QPushButton#DangerBtn:hover {
                background-color: #FEF2F2;
                border-color: #DC2626;
            }
            QTreeWidget {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 4px;
                padding: 4px;
            }
            QTreeWidget::item { padding: 4px 2px; }
            QTreeWidget::item:selected {
                background-color: #DBEAFE;
                color: #1B365D;
                font-weight: bold;
            }
            QGroupBox {
                font-weight: bold;
                color: #1B365D;
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                margin-top: 10px;
                padding: 10px 10px 8px 10px;
                background-color: #FFFFFF;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 6px;
                background-color: #FFFFFF;
            }
            QLineEdit, QComboBox {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 4px;
                padding: 4px 6px;
                min-height: 22px;
            }
            QLineEdit:focus, QComboBox:focus {
                border: 1.5px solid #2563EB;
            }
            QTabWidget::pane {
                border: 1px solid #CBD5E1;
                background: #F8FAFC;
                border-radius: 4px;
            }
            QTabBar::tab {
                background: #E2E8F0;
                color: #334E68;
                padding: 7px 16px;
                margin-right: 2px;
                border-top-left-radius: 4px;
                border-top-right-radius: 4px;
                font-weight: 600;
            }
            QTabBar::tab:selected {
                background: #FFFFFF;
                color: #1B365D;
                border-top: 2px solid #1B365D;
            }
            QTableWidget {
                background-color: #FFFFFF;
                gridline-color: #CBD5E1;
                border: 1px solid #CBD5E1;
            }
            QHeaderView::section {
                background-color: #1B365D;
                color: #FFFFFF;
                font-weight: bold;
                padding: 4px 6px;
                border: 1px solid #334E68;
            }
        """)

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        main_lay = QVBoxLayout(central)
        main_lay.setContentsMargins(0, 0, 0, 0)
        main_lay.setSpacing(0)

        # ---- TOP MARITIME NAVY HEADER BAR ----
        top_bar = QFrame()
        top_bar.setObjectName("TopBar")
        top_lay = QHBoxLayout(top_bar)
        top_lay.setContentsMargins(14, 10, 14, 10)

        title_col = QVBoxLayout()
        title_col.setSpacing(1)
        lbl_title = QLabel("MARITIME LOP & NOR MANAGER")
        lbl_title.setObjectName("AppTitle")
        self.lbl_vessel_banner = QLabel()
        self.lbl_vessel_banner.setObjectName("AppSubtitle")
        self._update_vessel_banner()
        title_col.addWidget(lbl_title)
        title_col.addWidget(self.lbl_vessel_banner)
        top_lay.addLayout(title_col, 1)

        btn_add_form = QPushButton("+ Add / Import New LOP Form")
        btn_add_form.setObjectName("AddFormBtn")
        btn_add_form.setToolTip("Import an existing Word/Text LOP or create a new custom form synced to software format")
        btn_add_form.clicked.connect(self._open_add_custom_form_dialog)

        btn_profile = QPushButton("Ship Particulars / Settings")
        btn_profile.setObjectName("TopAction")
        btn_profile.clicked.connect(self._open_profile_dialog)

        btn_master = QPushButton("Export Full Master (.docx)")
        btn_master.setObjectName("TopAction")
        btn_master.clicked.connect(self._export_full_master)

        top_lay.addWidget(btn_add_form)
        top_lay.addWidget(btn_profile)
        top_lay.addWidget(btn_master)
        main_lay.addWidget(top_bar)

        # ---- MAIN SPLITTER (LEFT TREE | RIGHT WORKSPACE) ----
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.setContentsMargins(10, 10, 10, 6)

        # Left Panel: Search + 5-Group Form Library
        left_panel = QWidget()
        left_lay = QVBoxLayout(left_panel)
        left_lay.setContentsMargins(0, 0, 6, 0)
        left_lay.setSpacing(6)

        self.le_search = QLineEdit()
        self.le_search.setPlaceholderText("Search 68 forms (e.g. 1.01, NOR, draft, rain, bunker)...")
        self.le_search.textChanged.connect(self._filter_tree)
        left_lay.addWidget(self.le_search)

        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.itemSelectionChanged.connect(self._on_tree_selection)
        left_lay.addWidget(self.tree, 1)
        left_panel.setMinimumWidth(300)
        left_panel.setMaximumWidth(460)
        self.splitter.addWidget(left_panel)

        # Right Panel: Selected Form Banner + Action Toolbar + Tabs
        right_panel = QWidget()
        right_lay = QVBoxLayout(right_panel)
        right_lay.setContentsMargins(6, 0, 0, 0)
        right_lay.setSpacing(8)

        # Form Title Header Card
        info_card = QFrame()
        info_card.setStyleSheet(
            "QFrame { background-color: #FFFFFF; border: 1px solid #CBD5E1; "
            "border-left: 5px solid #1B365D; border-radius: 4px; }"
        )
        info_lay = QVBoxLayout(info_card)
        info_lay.setContentsMargins(10, 8, 10, 8)
        info_lay.setSpacing(2)
        self.lbl_form_en = QLabel("Select a form on the left")
        self.lbl_form_en.setStyleSheet("font-size: 11pt; font-weight: bold; color: #1B365D; border: none;")
        self.lbl_form_en.setWordWrap(True)
        self.lbl_form_vn = QLabel("")
        self.lbl_form_vn.setStyleSheet("font-size: 9pt; color: #475569; border: none;")
        self.lbl_form_vn.setWordWrap(True)
        info_lay.addWidget(self.lbl_form_en)
        info_lay.addWidget(self.lbl_form_vn)
        right_lay.addWidget(info_card)

        # Action Bar
        act_lay = QHBoxLayout()
        act_lay.setSpacing(6)

        btn_save = QPushButton("Save (Ctrl+S)")
        btn_save.setObjectName("SaveBtn")
        btn_save.setToolTip("Save current work now — automatically restored next time you open the app")
        btn_save.clicked.connect(lambda: self._save_workspace(manual=True))

        btn_autofill = QPushButton("Auto-Fill Ship Info")
        btn_autofill.clicked.connect(self._apply_ship_profile_to_current)

        btn_now_all = QPushButton("Set Today's Date")
        btn_now_all.clicked.connect(self._set_header_date_today)

        btn_clear = QPushButton("Clear Form")
        btn_clear.clicked.connect(self._clear_current_form)

        btn_save_draft = QPushButton("Save Draft")
        btn_save_draft.setToolTip("Save a snapshot copy to the Saved Drafts archive list")
        btn_save_draft.clicked.connect(self._save_current_draft)

        self.btn_edit_custom = QPushButton("Edit Custom Form")
        self.btn_edit_custom.setToolTip("Edit template wording, header, or table of this custom LOP form")
        self.btn_edit_custom.clicked.connect(self._edit_current_custom_form)
        self.btn_edit_custom.setVisible(False)

        self.btn_del_custom = QPushButton("Delete Custom")
        self.btn_del_custom.setObjectName("DangerBtn")
        self.btn_del_custom.setToolTip("Delete this user-added custom form")
        self.btn_del_custom.clicked.connect(self._delete_current_custom_form)
        self.btn_del_custom.setVisible(False)

        btn_export_docx = QPushButton("Export Word (.docx)")
        btn_export_docx.setObjectName("PrimaryBtn")
        btn_export_docx.clicked.connect(self._export_current_docx)

        btn_export_pdf = QPushButton("Export PDF (.pdf)")
        btn_export_pdf.setObjectName("PdfBtn")
        btn_export_pdf.clicked.connect(self._export_current_pdf)

        act_lay.addWidget(btn_save)
        act_lay.addWidget(btn_autofill)
        act_lay.addWidget(btn_now_all)
        act_lay.addWidget(btn_clear)
        act_lay.addWidget(btn_save_draft)
        act_lay.addWidget(self.btn_edit_custom)
        act_lay.addWidget(self.btn_del_custom)
        act_lay.addStretch(1)
        act_lay.addWidget(btn_export_docx)
        act_lay.addWidget(btn_export_pdf)
        right_lay.addLayout(act_lay)

        # Tabs: Editor | Live Preview | Saved Drafts
        self.tabs = QTabWidget()
        self.tabs.currentChanged.connect(self._on_tab_changed)

        # Tab 1: Scrollable Form Editor
        self.editor_scroll = QScrollArea()
        self.editor_scroll.setWidgetResizable(True)
        self.editor_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.editor_container = QWidget()
        self.editor_layout = QVBoxLayout(self.editor_container)
        self.editor_layout.setContentsMargins(10, 10, 10, 14)
        self.editor_layout.setSpacing(10)
        self.editor_scroll.setWidget(self.editor_container)
        self.tabs.addTab(self.editor_scroll, "Form Editor  (Điền biểu mẫu)")

        # Tab 2: Live Preview
        preview_w = QWidget()
        prev_lay = QVBoxLayout(preview_w)
        prev_lay.setContentsMargins(10, 10, 10, 10)
        self.txt_preview = QPlainTextEdit()
        self.txt_preview.setReadOnly(True)
        self.txt_preview.setFont(QFont("Consolas", 9.5))
        prev_lay.addWidget(self.txt_preview)
        self.tabs.addTab(preview_w, "Live Text Preview  (Xem trước)")

        # Tab 3: Saved Drafts
        drafts_w = QWidget()
        dr_lay = QVBoxLayout(drafts_w)
        dr_lay.setContentsMargins(10, 10, 10, 10)
        dr_lay.setSpacing(8)

        dr_btns = QHBoxLayout()
        btn_load_dr = QPushButton("Open Selected Draft")
        btn_load_dr.setObjectName("PrimaryBtn")
        btn_load_dr.clicked.connect(self._load_selected_draft)
        btn_del_dr = QPushButton("Delete Selected")
        btn_del_dr.clicked.connect(self._delete_selected_draft)
        btn_ref_dr = QPushButton("Refresh")
        btn_ref_dr.clicked.connect(self._refresh_drafts_table)
        dr_btns.addWidget(btn_load_dr)
        dr_btns.addWidget(btn_del_dr)
        dr_btns.addWidget(btn_ref_dr)
        dr_btns.addStretch(1)
        dr_lay.addLayout(dr_btns)

        self.tbl_drafts = QTableWidget(0, 5)
        self.tbl_drafts.setHorizontalHeaderLabels(["Form", "Title", "Voyage", "Port", "Saved At"])
        self.tbl_drafts.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_drafts.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_drafts.horizontalHeader().setStretchLastSection(True)
        self.tbl_drafts.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.tbl_drafts.doubleClicked.connect(self._load_selected_draft)
        dr_lay.addWidget(self.tbl_drafts, 1)

        self.tabs.addTab(drafts_w, "Saved Drafts  (Bản nháp đã lưu)")
        right_lay.addWidget(self.tabs, 1)

        self.splitter.addWidget(right_panel)
        saved_sizes = self.workspace.get("splitter_sizes", [350, 950])
        if isinstance(saved_sizes, list) and len(saved_sizes) == 2 and sum(saved_sizes) > 200:
            self.splitter.setSizes([int(saved_sizes[0]), int(saved_sizes[1])])
        else:
            self.splitter.setSizes([350, 950])
        main_lay.addWidget(self.splitter, 1)

        self.status = QStatusBar()
        self.setStatusBar(self.status)
        self.status.showMessage("Ready — 68 standardized maritime forms loaded (100% offline).")

    def _restore_last_session(self) -> None:
        """Restore the exact form, inputs, and tab from the user's previous session."""
        if not self.engine.forms:
            return
        last_code = str(self.workspace.get("last_form_code", "1.01") or "1.01")
        if last_code not in self.engine._forms_by_code:
            last_code = self.engine.forms[0].code

        self._select_form_by_code(last_code, block_signals=True)
        self._load_form(last_code, stash_previous=False)

        last_tab = int(self.workspace.get("last_tab_index", 0) or 0)
        if 0 <= last_tab < self.tabs.count():
            self.tabs.setCurrentIndex(last_tab)

        last_saved = str(self.workspace.get("last_saved_at", "") or "").strip()
        if last_saved:
            self.status.showMessage(f"Restored last session: Form {last_code} (last saved {last_saved}).")

    def _commit_active_editors(self) -> None:
        """Ensure any active QTableWidget cell editor commits its text before collecting values."""
        fw = QApplication.focusWidget()
        if fw is not None:
            for tw in self.table_widgets.values():
                if tw.isAncestorOf(fw):
                    fw.clearFocus()
                    break

    def _stash_current_form_state(self) -> None:
        """Store the currently open form's field and table values into self.workspace."""
        if self.current_form is None:
            return
        if not self.field_widgets and not self.table_widgets:
            return
        self._commit_active_editors()
        f_vals, t_vals = self._collect_values()
        forms_data = self.workspace.setdefault("forms_data", {})
        forms_data[self.current_form.code] = {
            "fields": f_vals,
            "tables": t_vals,
        }
        self.workspace["last_form_code"] = self.current_form.code
        self.workspace["last_tab_index"] = self.tabs.currentIndex()
        self.workspace["splitter_sizes"] = self.splitter.sizes()
        self.workspace["last_saved_at"] = datetime.now().strftime("%d/%b/%y %H:%M:%S")

    def _save_workspace(self, manual: bool = False) -> None:
        """Persist workspace state and profile immediately to disk."""
        self._stash_current_form_state()
        save_workspace(self.workspace)
        save_profile(self.profile)
        if manual:
            ts = datetime.now().strftime("%H:%M:%S")
            code = self.current_form.code if self.current_form else ""
            self.status.showMessage(
                f"Saved Form {code} at {ts} — your work will be restored next time you open the app."
            )

    def _update_vessel_banner(self) -> None:
        v = self.profile.get("vessel_name", "").strip()
        imo = self.profile.get("imo_no", "").strip()
        voy = self.profile.get("default_voyage", "").strip()
        total_n = len(self.engine.forms)
        custom_n = sum(1 for f in self.engine.forms if f.is_custom)
        count_txt = f"{total_n} Shipboard Forms ({custom_n} Custom)" if custom_n else f"{total_n} Standardized Shipboard Forms"
        if v:
            parts = [f"M/V {v}"]
            if imo:
                parts.append(f"IMO: {imo}")
            if voy:
                parts.append(f"Voy: {voy}")
            self.lbl_vessel_banner.setText("  |  ".join(parts) + f"   —   {count_txt}")
        else:
            self.lbl_vessel_banner.setText(f"{count_txt}   |   Click 'Ship Particulars / Settings' to save Vessel Name, IMO & Master Name")

    def _populate_tree(self) -> None:
        self.tree.clear()
        group_nodes: Dict[int, QTreeWidgetItem] = {}
        for fs in self.engine.forms:
            if fs.group_num not in group_nodes:
                g_item = QTreeWidgetItem([f"{fs.group_vn}"])
                g_item.setData(0, Qt.ItemDataRole.UserRole, None)
                f = g_item.font(0)
                f.setBold(True)
                g_item.setFont(0, f)
                self.tree.addTopLevelItem(g_item)
                g_item.setExpanded(fs.group_num == 1)
                group_nodes[fs.group_num] = g_item
            tag = " [Custom]" if fs.is_custom else ""
            c_item = QTreeWidgetItem([f"{fs.code} — {fs.title_en}{tag}"])
            c_item.setData(0, Qt.ItemDataRole.UserRole, fs.code)
            c_item.setToolTip(0, f"{fs.code}: {fs.title_en}\n{fs.title_vn}\nIssuer: {fs.issuer}")
            group_nodes[fs.group_num].addChild(c_item)

    def _filter_tree(self, query: str) -> None:
        q = query.strip().lower()
        for gi in range(self.tree.topLevelItemCount()):
            g_item = self.tree.topLevelItem(gi)
            any_visible = False
            for ci in range(g_item.childCount()):
                c_item = g_item.child(ci)
                code = c_item.data(0, Qt.ItemDataRole.UserRole)
                fs = self.engine.get_form(code)
                hay = f"{fs.code} {fs.title_en} {fs.title_vn} {fs.issuer}".lower()
                match = (not q) or (q in hay)
                c_item.setHidden(not match)
                if match:
                    any_visible = True
            g_item.setHidden(not any_visible)
            if q and any_visible:
                g_item.setExpanded(True)

    def _select_form_by_code(self, target_code: str, block_signals: bool = False) -> None:
        if block_signals:
            self.tree.blockSignals(True)
        try:
            for gi in range(self.tree.topLevelItemCount()):
                g_item = self.tree.topLevelItem(gi)
                for ci in range(g_item.childCount()):
                    c_item = g_item.child(ci)
                    if c_item.data(0, Qt.ItemDataRole.UserRole) == target_code:
                        g_item.setExpanded(True)
                        self.tree.setCurrentItem(c_item)
                        return
        finally:
            if block_signals:
                self.tree.blockSignals(False)

    def _on_tree_selection(self) -> None:
        items = self.tree.selectedItems()
        if not items:
            return
        code = items[0].data(0, Qt.ItemDataRole.UserRole)
        if not code:
            return
        if self.current_form is not None and self.current_form.code == code:
            return
        self._load_form(code, stash_previous=True)

    def _clear_layout(self, layout) -> None:
        while layout.count():
            item = layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
            elif item.layout() is not None:
                self._clear_layout(item.layout())

    def _load_form(
        self,
        code: str,
        preset_values: Optional[Dict[str, Any]] = None,
        stash_previous: bool = True,
    ) -> None:
        if stash_previous and self.current_form is not None:
            self._save_workspace(manual=False)

        self.current_form = self.engine.get_form(code)
        self.active_draft_path = ""
        badge = "  [Custom Form]" if self.current_form.is_custom else ""
        self.lbl_form_en.setText(f"Form {self.current_form.code} — {self.current_form.title_en}{badge}")
        self.lbl_form_vn.setText(f"{self.current_form.title_vn}   |   Issuer: {self.current_form.issuer}")
        self.btn_edit_custom.setVisible(self.current_form.is_custom)
        self.btn_del_custom.setVisible(self.current_form.is_custom)

        self.current_fields, self.current_tables = self.engine.parse_form_fields(code)
        self.field_widgets.clear()
        self.table_widgets.clear()
        self._clear_layout(self.editor_layout)

        # Group fields by section in clean order
        section_order = ["Letterhead", "Header Details", "Body & Options", "Signatures & Receipt"]
        grouped: Dict[str, List[FieldSpec]] = {s: [] for s in section_order}
        for fld in self.current_fields:
            grouped.setdefault(fld.section, []).append(fld)

        for sec_name in section_order:
            sec_fields = grouped.get(sec_name, [])
            if not sec_fields:
                continue
            gb = QGroupBox(sec_name.replace("&", "&&"))
            flay = QFormLayout(gb)
            flay.setSpacing(7)
            flay.setLabelAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

            for fld in sec_fields:
                if fld.kind == "date":
                    w = DatePickerField(is_utc=("utc" in fld.label.lower()))
                    self.field_widgets[fld.key] = ("date", w)
                    flay.addRow(f"{fld.label}:", w)
                elif fld.kind == "time":
                    w = TimePickerField(fld.options, is_utc=("utc" in fld.label.lower()))
                    self.field_widgets[fld.key] = ("time", w)
                    flay.addRow(f"{fld.label}:", w)
                elif fld.kind in ("dropdown", "combobox"):
                    cb = QComboBox()
                    cb.setEditable(fld.kind == "combobox")
                    cb.addItem("")
                    for opt in fld.options:
                        cb.addItem(opt)
                    if fld.options:
                        cb.setCurrentIndex(1)
                    self.field_widgets[fld.key] = ("combo", cb)
                    flay.addRow(f"{fld.label}:", cb)
                elif fld.kind == "checkbox":
                    chk = QCheckBox(fld.label)
                    self.field_widgets[fld.key] = ("checkbox", chk)
                    flay.addRow("", chk)
                else:
                    le = QLineEdit()
                    le.setPlaceholderText(fld.label)
                    self.field_widgets[fld.key] = ("text", le)
                    flay.addRow(f"{fld.label}:", le)

            self.editor_layout.addWidget(gb)

            # Place Data Tables right after Body & Options
            if sec_name == "Body & Options" and self.current_tables:
                for ti, dt in enumerate(self.current_tables, 1):
                    t_gb = QGroupBox(f"Data Table {ti}  (Bảng dữ liệu trong biểu mẫu)")
                    t_lay = QVBoxLayout(t_gb)
                    headers = dt["headers"]
                    rows = dt["rows"]
                    tw = QTableWidget(len(rows), len(headers))
                    tw.setHorizontalHeaderLabels(headers)
                    tw.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
                    tw.setMinimumHeight(min(260, 44 + len(rows) * 34))
                    for ri, r_vals in enumerate(rows):
                        for ci, val in enumerate(r_vals):
                            tw.setItem(ri, ci, QTableWidgetItem(val))
                    self.table_widgets[dt["key"]] = tw
                    t_lay.addWidget(tw)
                    self.editor_layout.addWidget(t_gb)

        self.editor_layout.addStretch(1)

        saved_for_form = self.workspace.get("forms_data", {}).get(code)
        if preset_values is not None:
            self._apply_saved_values(preset_values)
        elif isinstance(saved_for_form, dict) and (saved_for_form.get("fields") or saved_for_form.get("tables")):
            self._apply_saved_values(saved_for_form)
        else:
            self._apply_ship_profile_to_current(quiet=True)
            self._set_header_date_today(quiet=True)

        self.workspace["last_form_code"] = code
        if self.tabs.currentIndex() == 1:
            f_vals, t_vals = self._collect_values()
            self.txt_preview.setPlainText(self.engine.render_plain_preview(code, f_vals, t_vals))

        self.status.showMessage(f"Loaded Form {code} — {len(self.current_fields)} fields, {len(self.current_tables)} data table(s).")

    def _collect_values(self) -> Tuple[Dict[str, Any], Dict[str, List[List[str]]]]:
        f_vals: Dict[str, Any] = {}
        for key, (kind, w) in self.field_widgets.items():
            if kind == "date":
                f_vals[key] = w.value()
            elif kind == "time":
                f_vals[key] = w.value()
            elif kind == "combo":
                f_vals[key] = w.currentText().strip()
            elif kind == "checkbox":
                f_vals[key] = w.isChecked()
            else:
                f_vals[key] = w.text().strip()

        t_vals: Dict[str, List[List[str]]] = {}
        for t_key, tw in self.table_widgets.items():
            grid: List[List[str]] = []
            for ri in range(tw.rowCount()):
                row_list: List[str] = []
                for ci in range(tw.columnCount()):
                    it = tw.item(ri, ci)
                    row_list.append(it.text() if it else "")
                grid.append(row_list)
            t_vals[t_key] = grid
        return f_vals, t_vals

    def _apply_saved_values(self, saved: Dict[str, Any]) -> None:
        f_vals = saved.get("fields", {})
        t_vals = saved.get("tables", {})
        for key, (kind, w) in self.field_widgets.items():
            if key not in f_vals:
                continue
            val = f_vals[key]
            if kind == "date":
                w.set_value(val)
            elif kind == "time":
                w.set_value(val)
            elif kind == "combo":
                w.setCurrentText(str(val or ""))
            elif kind == "checkbox":
                w.setChecked(bool(val))
            else:
                w.setText(str(val or ""))

        for t_key, tw in self.table_widgets.items():
            if t_key not in t_vals:
                continue
            grid = t_vals[t_key]
            for ri in range(min(tw.rowCount(), len(grid))):
                for ci in range(min(tw.columnCount(), len(grid[ri]))):
                    tw.setItem(ri, ci, QTableWidgetItem(str(grid[ri][ci])))

    def _apply_ship_profile_to_current(self, quiet: bool = False) -> None:
        filled = 0
        for fld in self.current_fields:
            if not fld.autofill_key:
                continue
            p_val = str(self.profile.get(fld.autofill_key, "") or "").strip()
            if not p_val:
                continue
            if fld.key in self.field_widgets:
                kind, w = self.field_widgets[fld.key]
                if kind == "text":
                    w.setText(p_val)
                    filled += 1
        # Also apply default Charter Party Date if configured
        cp_date = str(self.profile.get("default_cp_date", "") or "").strip()
        if cp_date:
            for fld in self.current_fields:
                if "charter party date" in fld.label.lower() and fld.key in self.field_widgets:
                    kind, w = self.field_widgets[fld.key]
                    if kind == "combo":
                        w.setCurrentText(f"Charter Party dated {cp_date}")
                        filled += 1
        if not quiet:
            self.status.showMessage(f"Auto-filled {filled} ship particular field(s) from saved profile.")

    def _set_header_date_today(self, quiet: bool = False) -> None:
        today_lt = fmt_dd_mmm_yy(datetime.now())
        for fld in self.current_fields:
            if fld.section == "Header Details" and fld.kind == "date" and fld.label.upper() == "DATE":
                kind, w = self.field_widgets[fld.key]
                if kind == "date":
                    w.set_value(today_lt)
        if not quiet:
            self.status.showMessage(f"Header DATE set to today ({today_lt}).")

    def _clear_current_form(self) -> None:
        for key, (kind, w) in self.field_widgets.items():
            if kind == "date":
                w.set_value("")
            elif kind == "time":
                w.set_value("")
            elif kind == "combo":
                w.setCurrentIndex(0)
            elif kind == "checkbox":
                w.setChecked(False)
            else:
                w.setText("")
        for dt in self.current_tables:
            tw = self.table_widgets.get(dt["key"])
            if tw is not None:
                for ri, r_vals in enumerate(dt["rows"]):
                    for ci, val in enumerate(r_vals):
                        tw.setItem(ri, ci, QTableWidgetItem(val))
        if self.current_form is not None:
            self.workspace.get("forms_data", {}).pop(self.current_form.code, None)
            save_workspace(self.workspace)
        self.status.showMessage("Form fields cleared.")

    def _open_profile_dialog(self) -> None:
        dlg = ShipProfileDialog(self.profile, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.profile = dlg.get_profile()
            save_profile(self.profile)
            self._update_vessel_banner()
            self._apply_ship_profile_to_current(quiet=False)
            self._save_workspace(manual=False)

    def _on_tab_changed(self, idx: int) -> None:
        self.workspace["last_tab_index"] = idx
        if idx == 1 and self.current_form is not None:
            self._commit_active_editors()
            f_vals, t_vals = self._collect_values()
            txt = self.engine.render_plain_preview(self.current_form.code, f_vals, t_vals)
            self.txt_preview.setPlainText(txt)
        elif idx == 2:
            self._refresh_drafts_table()

    def _default_export_name(self, ext: str) -> str:
        assert self.current_form is not None
        code = self.current_form.code.replace(".", "_")
        short_title = "".join(c if c.isalnum() or c in " -_" else "" for c in self.current_form.title_en)[:36].strip().replace(" ", "_")
        date_tag = datetime.now().strftime("%d%b%y")
        base_dir = self.profile.get("last_export_dir", "") or os.path.expanduser("~/Documents")
        if not os.path.isdir(base_dir):
            base_dir = os.path.expanduser("~")
        return os.path.join(base_dir, f"Form_{code}_{short_title}_{date_tag}.{ext}")

    def _export_current_docx(self) -> None:
        if not self.current_form:
            return
        self._save_workspace(manual=False)
        suggested = self._default_export_name("docx")
        out_path, _ = QFileDialog.getSaveFileName(
            self, "Export Form to Microsoft Word (.docx)", suggested, "Word Document (*.docx)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".docx"):
            out_path += ".docx"
        try:
            f_vals, t_vals = self._collect_values()
            self.engine.export_docx(
                self.current_form.code,
                out_path,
                f_vals,
                t_vals,
                clean_print_mode=bool(self.profile.get("export_clean_text", True)),
                stamp_image_path=str(self.profile.get("stamp_image_path", "") or ""),
            )
            self.profile["last_export_dir"] = os.path.dirname(out_path)
            save_profile(self.profile)
            self.status.showMessage(f"Exported Word document: {out_path}")
            if self.profile.get("auto_open_exported", True):
                open_file_default(out_path)
            else:
                QMessageBox.information(self, "Export Complete", f"Saved Word document:\n{out_path}")
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", f"Failed to export DOCX:\n{exc}")

    def _export_current_pdf(self) -> None:
        if not self.current_form:
            return
        self._save_workspace(manual=False)
        suggested = self._default_export_name("pdf")
        out_path, _ = QFileDialog.getSaveFileName(
            self, "Export Form to PDF (.pdf)", suggested, "PDF Document (*.pdf)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".pdf"):
            out_path += ".pdf"
        tmp_docx = None
        try:
            f_vals, t_vals = self._collect_values()
            stamp = str(self.profile.get("stamp_image_path", "") or "")
            fd, tmp_docx = tempfile.mkstemp(suffix=".docx")
            os.close(fd)
            self.engine.export_docx(
                self.current_form.code,
                tmp_docx,
                f_vals,
                t_vals,
                clean_print_mode=True,
                stamp_image_path=stamp,
            )
            export_pdf(tmp_docx, out_path, prefer_word=True, stamp_image_path=stamp)
            self.profile["last_export_dir"] = os.path.dirname(out_path)
            save_profile(self.profile)
            self.status.showMessage(f"Exported PDF document: {out_path}")
            if self.profile.get("auto_open_exported", True):
                open_file_default(out_path)
            else:
                QMessageBox.information(self, "Export Complete", f"Saved PDF document:\n{out_path}")
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", f"Failed to export PDF:\n{exc}")
        finally:
            if tmp_docx and os.path.exists(tmp_docx):
                try:
                    os.remove(tmp_docx)
                except Exception:
                    pass

    def _open_add_custom_form_dialog(self) -> None:
        self._save_workspace(manual=False)
        dlg = CustomFormDialog(self.engine, existing_meta=None, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        spec = dlg.get_spec()
        if not spec:
            return
        try:
            fs = self.engine.add_or_update_custom_form(spec)
            self._populate_tree()
            self._update_vessel_banner()
            self._select_form_by_code(fs.code, block_signals=True)
            self._load_form(fs.code, stash_previous=False)
            self._save_workspace(manual=False)
            self.tabs.setCurrentIndex(0)
            self.status.showMessage(
                f"Added & synced custom Form {fs.code} ({fs.title_en}) into Group {fs.group_num}."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Add Custom Form Error", f"Failed to add custom form:\n{exc}")

    def _edit_current_custom_form(self) -> None:
        if not self.current_form or not self.current_form.is_custom:
            return
        old_code = self.current_form.code
        dlg = CustomFormDialog(self.engine, existing_meta=self.current_form.custom_meta, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        spec = dlg.get_spec()
        if not spec:
            return
        try:
            fs = self.engine.add_or_update_custom_form(spec, old_code=old_code)
            # Clear stale cached keys for the edited form since structure may have changed
            self.workspace.get("forms_data", {}).pop(old_code, None)
            self.workspace.get("forms_data", {}).pop(fs.code, None)
            self._populate_tree()
            self._update_vessel_banner()
            self._select_form_by_code(fs.code, block_signals=True)
            self._load_form(fs.code, stash_previous=False)
            self._save_workspace(manual=False)
            self.status.showMessage(f"Updated & re-synced custom Form {fs.code}.")
        except Exception as exc:
            QMessageBox.critical(self, "Edit Custom Form Error", f"Failed to update custom form:\n{exc}")

    def _delete_current_custom_form(self) -> None:
        if not self.current_form or not self.current_form.is_custom:
            return
        code = self.current_form.code
        title = self.current_form.title_en
        ans = QMessageBox.question(
            self,
            "Delete Custom Form",
            f"Permanently delete custom Form {code} ({title}) from the software?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        try:
            self.engine.remove_custom_form(code)
            self.workspace.get("forms_data", {}).pop(code, None)
            self._populate_tree()
            self._update_vessel_banner()
            self._select_form_by_code("1.01", block_signals=True)
            self._load_form("1.01", stash_previous=False)
            self._save_workspace(manual=False)
            self.status.showMessage(f"Deleted custom Form {code}.")
        except Exception as exc:
            QMessageBox.critical(self, "Delete Error", f"Could not delete custom form:\n{exc}")

    def _export_full_master(self) -> None:
        base_dir = self.profile.get("last_export_dir", "") or os.path.expanduser("~/Documents")
        total_n = len(self.engine.forms)
        suggested = os.path.join(base_dir, f"Maritime_LOP_Blank_Forms_{total_n}_Master.docx")
        out_path, _ = QFileDialog.getSaveFileName(
            self, f"Save Complete {total_n}-Form Master Blank Library (.docx)", suggested, "Word Document (*.docx)"
        )
        if not out_path:
            return
        try:
            self.engine.export_full_master_with_custom(out_path)
            self.status.showMessage(f"Saved complete {total_n}-form master DOCX: {out_path}")
            if self.profile.get("auto_open_exported", True):
                open_file_default(out_path)
        except Exception as exc:
            QMessageBox.critical(self, "Error", f"Could not save master file:\n{exc}")

    def _save_current_draft(self) -> None:
        if not self.current_form:
            return
        self._save_workspace(manual=False)
        f_vals, t_vals = self._collect_values()
        voy = self.profile.get("default_voyage", "")
        port = self.profile.get("default_port", "")
        for fld in self.current_fields:
            if "voyage" in fld.label.lower() and f_vals.get(fld.key):
                voy = str(f_vals[fld.key])
            if "port" in fld.label.lower() and f_vals.get(fld.key):
                port = str(f_vals[fld.key])

        path = save_draft(
            form_code=self.current_form.code,
            form_title=self.current_form.title_en,
            values={"fields": f_vals, "tables": t_vals},
            voyage=voy,
            port=port,
            existing_path=self.active_draft_path,
        )
        self.active_draft_path = path
        self._refresh_drafts_table()
        self.status.showMessage(f"Draft saved for Form {self.current_form.code}.")

    def _refresh_drafts_table(self) -> None:
        self._drafts_cache = list_drafts()
        self.tbl_drafts.setRowCount(len(self._drafts_cache))
        for ri, d in enumerate(self._drafts_cache):
            self.tbl_drafts.setItem(ri, 0, QTableWidgetItem(str(d.get("form_code", ""))))
            self.tbl_drafts.setItem(ri, 1, QTableWidgetItem(str(d.get("form_title", ""))))
            self.tbl_drafts.setItem(ri, 2, QTableWidgetItem(str(d.get("voyage", ""))))
            self.tbl_drafts.setItem(ri, 3, QTableWidgetItem(str(d.get("port", ""))))
            self.tbl_drafts.setItem(ri, 4, QTableWidgetItem(str(d.get("saved_at", ""))))

    def _load_selected_draft(self) -> None:
        row = self.tbl_drafts.currentRow()
        if row < 0 or row >= len(self._drafts_cache):
            return
        d = self._drafts_cache[row]
        code = d.get("form_code")
        if code and code in self.engine._forms_by_code:
            self._select_form_by_code(code, block_signals=True)
            self._load_form(code, preset_values=d.get("values", {}), stash_previous=True)
            self.active_draft_path = d.get("_filepath", "")
            self.tabs.setCurrentIndex(0)
            self._save_workspace(manual=False)
            self.status.showMessage(f"Loaded saved draft for Form {code}.")

    def _delete_selected_draft(self) -> None:
        row = self.tbl_drafts.currentRow()
        if row < 0 or row >= len(self._drafts_cache):
            return
        d = self._drafts_cache[row]
        ans = QMessageBox.question(
            self,
            "Delete Draft",
            f"Delete saved draft for Form {d.get('form_code')} ({d.get('saved_at')})?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans == QMessageBox.StandardButton.Yes:
            delete_draft(d.get("_filepath", ""))
            self._refresh_drafts_table()

    def _restore_geometry(self) -> None:
        g = self.profile.get("window_geometry", {})
        w = int(g.get("width", 1320))
        h = int(g.get("height", 840))
        x = int(g.get("x", 80))
        y = int(g.get("y", 40))
        self.resize(max(960, w), max(640, h))
        self.move(max(0, x), max(0, y))
        if g.get("maximized", False):
            self.showMaximized()

    def closeEvent(self, event) -> None:
        rect = self.normalGeometry() if self.isMaximized() else self.geometry()
        self.profile["window_geometry"] = {
            "width": rect.width(),
            "height": rect.height(),
            "x": rect.x(),
            "y": rect.y(),
            "maximized": self.isMaximized(),
        }
        self._save_workspace(manual=False)
        super().closeEvent(event)
