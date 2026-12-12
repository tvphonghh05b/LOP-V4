import os
from typing import Any, Dict

from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
)


class ShipProfileDialog(QDialog):
    """Dialog to configure Ship Particulars & Default Export Preferences (saved permanently)."""

    def __init__(self, profile: Dict[str, Any], parent=None):
        super().__init__(parent)
        self.setWindowTitle("Ship Particulars & Settings  |  Thông số Tàu")
        self.setMinimumWidth(540)
        self.profile = dict(profile)
        self._inputs: Dict[str, QLineEdit] = {}
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setSpacing(10)

        intro = QLabel(
            "Enter your vessel details once. They will auto-fill into all 68 LOP / NOR / LOI forms.\n"
            "Nhập thông số tàu một lần để tự động điền vào toàn bộ 68 biểu mẫu."
        )
        intro.setStyleSheet("color: #334E68; font-size: 9pt; padding-bottom: 4px;")
        intro.setWordWrap(True)
        root.addWidget(intro)

        form = QFormLayout()
        form.setSpacing(8)

        field_defs = [
            ("vessel_name", "Vessel Name (without M/V):"),
            ("imo_no", "IMO Number:"),
            ("flag", "Flag State:"),
            ("call_sign", "Call Sign:"),
            ("port_of_registry", "Port of Registry:"),
            ("gt", "Gross Tonnage (GT):"),
            ("nt", "Net Tonnage (NT):"),
            ("master_name", "Master Full Name:"),
            ("chief_officer_name", "Chief Officer Name:"),
            ("chief_engineer_name", "Chief Engineer Name:"),
            ("default_port", "Current Port / Anchorage:"),
            ("default_voyage", "Current Voyage No.:"),
            ("default_cargo", "Current Cargo Name:"),
            ("default_cp_date", "Charter Party Date (dd/MMM/yy):"),
        ]

        for key, label in field_defs:
            le = QLineEdit(str(self.profile.get(key, "") or ""))
            if key == "vessel_name":
                le.setPlaceholderText("e.g. QUEEN BAY")
            elif key == "default_cp_date":
                le.setPlaceholderText("e.g. 12/Dec/26 (leave blank if unknown)")
            self._inputs[key] = le
            form.addRow(label, le)

        # Optional Ship's Stamp PNG picker
        stamp_row = QHBoxLayout()
        self.le_stamp = QLineEdit(str(self.profile.get("stamp_image_path", "") or ""))
        self.le_stamp.setPlaceholderText("Optional transparent PNG of Ship's Stamp / Signature")
        btn_browse = QPushButton("Browse...")
        btn_browse.clicked.connect(self._browse_stamp)
        btn_clear = QPushButton("Clear")
        btn_clear.clicked.connect(lambda: self.le_stamp.setText(""))
        stamp_row.addWidget(self.le_stamp, 1)
        stamp_row.addWidget(btn_browse)
        stamp_row.addWidget(btn_clear)
        form.addRow("Ship's Stamp (PNG):", stamp_row)

        root.addLayout(form)

        self.chk_clean = QCheckBox(
            "Clean Print/PDF Mode: Convert chosen dropdowns & dates to crisp plain text on export (Recommended)"
        )
        self.chk_clean.setChecked(bool(self.profile.get("export_clean_text", True)))
        root.addWidget(self.chk_clean)

        self.chk_open = QCheckBox("Automatically open exported DOCX / PDF file after saving")
        self.chk_open.setChecked(bool(self.profile.get("auto_open_exported", True)))
        root.addWidget(self.chk_open)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        btns.accepted.connect(self._on_save)
        btns.rejected.connect(self.reject)
        root.addWidget(btns)

    def _browse_stamp(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Ship's Stamp Image (PNG / JPG)",
            os.path.dirname(self.le_stamp.text()) if self.le_stamp.text() else "",
            "Images (*.png *.jpg *.jpeg);;All Files (*.*)",
        )
        if path:
            self.le_stamp.setText(path)

    def _on_save(self) -> None:
        for key, le in self._inputs.items():
            self.profile[key] = le.text().strip()
        self.profile["stamp_image_path"] = self.le_stamp.text().strip()
        self.profile["export_clean_text"] = self.chk_clean.isChecked()
        self.profile["auto_open_exported"] = self.chk_open.isChecked()
        self.accept()

    def get_profile(self) -> Dict[str, Any]:
        return self.profile
