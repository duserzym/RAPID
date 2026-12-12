from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path

from PySide6 import QtCore, QtGui, QtWidgets

from rapid_main.data_model import SpecimenMeta
from rapid_main.glass_theme import TOKENS, set_semantic_status
from rapid_main.measurement_worker import MeasurementWorker, NoCommBackend, StepResult
from rapidpy_common.glass import (
    GLASS,
    apply_glass_shadow,
    apply_glassmorphism_theme,
    install_glass_shell,
)
from rapidpy_common.ui import (
    apply_window_bounds_guard,
    load_app_icon,
    set_app_icon,
)


_ASSETS_DIR = Path(__file__).resolve().parent.parent / "assets"
_ICON_NAME = "manual_measurement_harness_icon.png"


HARNESS_GLASS_QSS = f"""
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QFrame#glassHeader {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255, 255, 255, 0.92), stop:1 rgba(255, 250, 248, 0.78));
    border: 1px solid rgba(122, 2, 25, 0.20);
    border-radius: 16px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#glassHeaderTitle {{
    color: {GLASS.maroon_dark};
    font-size: 19px;
    font-weight: 780;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#glassHeaderSubtitle {{
    color: {GLASS.muted};
    font-size: 11px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#brandMark {{
    background: transparent;
    border: none;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QFrame#card {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255, 255, 255, 0.88), stop:1 rgba(255, 252, 250, 0.72));
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-bottom-color: rgba(122, 2, 25, 0.16);
    border-radius: 15px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QFrame#actionsCard {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255, 255, 255, 0.92), stop:1 rgba(255, 249, 246, 0.78));
    border: 1px solid rgba(122, 2, 25, 0.18);
    border-radius: 14px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QFrame#subPanel {{
    background: rgba(250, 244, 241, 0.62);
    border: 1px solid rgba(122, 2, 25, 0.12);
    border-radius: 11px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QFrame#metaStrip {{
    background: rgba(255, 251, 244, 0.88);
    border: 1px solid rgba(180, 120, 10, 0.24);
    border-left: 4px solid {TOKENS.gold};
    border-top-left-radius: 4px;
    border-bottom-left-radius: 4px;
    border-top-right-radius: 10px;
    border-bottom-right-radius: 10px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#sectionEyebrow {{
    color: {TOKENS.maroon};
    font-size: 9.5px;
    font-weight: 760;
    letter-spacing: 0.7px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#cardTitle {{
    color: {GLASS.maroon_dark};
    font-size: 14px;
    font-weight: 760;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#subTitle {{
    color: {GLASS.maroon_dark};
    font-size: 11.5px;
    font-weight: 740;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#fieldLabel {{
    color: #3d3033;
    font-size: 11px;
    font-weight: 640;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#hint {{
    color: {GLASS.muted};
    font-size: 10.5px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#metaKey {{
    color: {GLASS.muted};
    font-size: 10px;
    font-weight: 700;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#metaValue {{
    color: {TOKENS.ink};
    font-family: Consolas, "Cascadia Mono", monospace;
    font-size: 10.5px;
    font-weight: 650;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#statusText {{
    color: #493b3e;
    background: rgba(255, 255, 255, 0.84);
    border: 1px solid rgba(73, 59, 62, 0.30);
    border-radius: 10px;
    padding: 4px 10px;
    font-size: 11px;
    font-weight: 720;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLabel#statusText[status="simulated"] {{
    color: #4c1d95;
    background: rgba(237, 233, 254, 0.94);
    border-color: rgba(109, 40, 217, 0.48);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QFrame#vDivider {{
    background: rgba(122, 2, 25, 0.16);
    min-width: 1px;
    max-width: 1px;
    border: none;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLineEdit {{
    min-height: 20px;
    padding: 3px 8px;
    border-radius: 8px;
    background: rgba(255, 255, 255, 0.94);
    border: 1px solid rgba(122, 2, 25, 0.24);
    color: {TOKENS.ink};
    font-size: 11px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QLineEdit:focus {{
    border: 2px solid {TOKENS.maroon};
    background: #ffffff;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton {{
    min-height: 24px;
    padding: 5px 13px;
    border-radius: 9px;
    font-size: 11.5px;
    font-weight: 620;
    color: {TOKENS.ink};
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255, 255, 255, 0.96), stop:1 rgba(250, 245, 242, 0.84));
    border: 1px solid rgba(122, 2, 25, 0.25);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton:hover {{
    background: #ffffff;
    border-color: rgba(122, 2, 25, 0.52);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton:pressed {{
    background: rgba(242, 228, 224, 0.96);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton:focus {{
    border: 2px solid {TOKENS.maroon};
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#accent {{
    color: #fff9eb;
    font-weight: 740;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 {TOKENS.maroon}, stop:1 {GLASS.maroon_dark});
    border: 1px solid rgba(76, 0, 16, 0.84);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#accent:hover {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #940422, stop:1 #5d0013);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#accent:pressed {{
    background: {GLASS.maroon_dark};
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#accent:focus {{
    border: 2px solid {TOKENS.gold};
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#secondaryTint {{
    color: {GLASS.maroon_dark};
    font-weight: 720;
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255, 246, 214, 0.96), stop:1 rgba(253, 232, 166, 0.84));
    border: 1px solid rgba(180, 120, 10, 0.55);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#secondaryTint:hover {{
    background: rgba(254, 240, 190, 0.98);
    border-color: rgba(146, 88, 6, 0.78);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#dangerHalt {{
    color: #ffffff;
    font-weight: 780;
    letter-spacing: 0.4px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #c81e2b, stop:1 #8e0f1c);
    border: 1px solid rgba(110, 12, 22, 0.92);
    padding: 5px 18px;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#dangerHalt:hover {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #dc2626, stop:1 #991b1b);
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#dangerHalt:pressed {{
    background: #7f1d1d;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPushButton#dangerHalt:focus {{
    border: 2px solid {TOKENS.gold};
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QPlainTextEdit#console {{
    background: #251a1e;
    color: #fff3d1;
    border-radius: 11px;
    border: 1px solid rgba(253, 181, 21, 0.34);
    padding: 9px 11px;
    font-family: Consolas, "Cascadia Mono", monospace;
    font-size: 10.5px;
    selection-background-color: {TOKENS.maroon};
    selection-color: #ffffff;
}}
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QScrollArea#configScroll,
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QScrollArea#configScroll > QWidget,
QMainWindow#manualHarnessWindow QWidget#glassBackdrop QScrollArea#configScroll > QWidget > QWidget {{
    background: transparent;
    border: none;
}}
"""


class MainWindow(QtWidgets.QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setObjectName("manualHarnessWindow")
        self.setWindowTitle("Manual Measurement and Holder Workflow Harness")
        self.setAccessibleName("Manual Measurement and Holder Workflow Harness")
        self.resize(980, 700)
        self._worker: MeasurementWorker | None = None
        self._closing = False
        workspace = QtWidgets.QWidget(self)
        root = QtWidgets.QVBoxLayout(workspace)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(9)

        root.addWidget(self._build_actions_card())

        columns = QtWidgets.QHBoxLayout()
        columns.setSpacing(10)
        columns.addWidget(self._build_config_card(), 42)
        columns.addWidget(self._build_log_card(), 58)
        root.addLayout(columns, 1)

        self._header = install_glass_shell(
            self,
            workspace,
            title="Manual Measurement & Holder Workflow Harness",
            subtitle="Offline No-Comm runner for holder checks and stepped manual specimen workflows",
            badge="WORKFLOW HARNESS",
            margins=10,
        )
        self._header.title_label.setWordWrap(True)
        set_semantic_status(
            self._header.status_chip,
            "NoCommBackend",
            "simulated",
            accessible_name="Backend mode status",
            show_prefix=True,
        )
        icon = load_app_icon(_ICON_NAME, _ASSETS_DIR)
        if not icon.isNull():
            brand = QtWidgets.QLabel()
            brand.setObjectName("brandMark")
            brand.setPixmap(icon.pixmap(36, 36))
            brand.setFixedSize(36, 36)
            header_layout = self._header.layout()
            if isinstance(header_layout, QtWidgets.QHBoxLayout):
                header_layout.insertWidget(0, brand, 0, QtCore.Qt.AlignmentFlag.AlignVCenter)

        self._configure_tab_order()
        self.setStyleSheet(HARNESS_GLASS_QSS)

    @staticmethod
    def _make_card_header(eyebrow: str, title: str) -> QtWidgets.QVBoxLayout:
        col = QtWidgets.QVBoxLayout()
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(1)
        eyebrow_lbl = QtWidgets.QLabel(eyebrow)
        eyebrow_lbl.setObjectName("sectionEyebrow")
        title_lbl = QtWidgets.QLabel(title)
        title_lbl.setObjectName("cardTitle")
        title_lbl.setWordWrap(True)
        col.addWidget(eyebrow_lbl)
        col.addWidget(title_lbl)
        return col

    def _build_config_card(self) -> QtWidgets.QFrame:
        card = QtWidgets.QFrame()
        card.setObjectName("card")
        outer = QtWidgets.QVBoxLayout(card)
        outer.setContentsMargins(13, 10, 13, 10)
        outer.setSpacing(8)

        outer.addLayout(self._make_card_header("WORKFLOW CONFIGURATION", "Manual Workflow Inputs"))

        scroll = QtWidgets.QScrollArea()
        scroll.setObjectName("configScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QtWidgets.QFrame.Shape.NoFrame)
        scroll.setFocusPolicy(QtCore.Qt.FocusPolicy.NoFocus)
        scroll_body = QtWidgets.QWidget()
        body_layout = QtWidgets.QVBoxLayout(scroll_body)
        body_layout.setContentsMargins(0, 0, 0, 0)
        body_layout.setSpacing(6)

        # Group 1: Specimen & Provenance (compact 2-row grid)
        spec_panel = QtWidgets.QFrame()
        spec_panel.setObjectName("subPanel")
        spec_vl = QtWidgets.QVBoxLayout(spec_panel)
        spec_vl.setContentsMargins(10, 8, 10, 9)
        spec_vl.setSpacing(6)

        spec_title = QtWidgets.QLabel("Specimen & Provenance")
        spec_title.setObjectName("subTitle")
        spec_vl.addWidget(spec_title)

        spec_grid = QtWidgets.QGridLayout()
        spec_grid.setContentsMargins(0, 0, 0, 0)
        spec_grid.setHorizontalSpacing(9)
        spec_grid.setVerticalSpacing(6)
        spec_grid.setColumnStretch(0, 1)
        spec_grid.setColumnStretch(1, 1)
        spec_grid.setColumnStretch(2, 1)

        self.specimen_name = QtWidgets.QLineEdit("MANUAL_TEST_01")
        self.specimen_name.setAccessibleName("Specimen name")
        self.specimen_name.setAccessibleDescription("Identifier for the specimen measured in the manual workflow")
        self.specimen_name.setPlaceholderText("e.g. MANUAL_TEST_01")

        self.sample_name = QtWidgets.QLineEdit("MANUAL_SAMPLE")
        self.sample_name.setAccessibleName("Sample name")
        self.sample_name.setAccessibleDescription("Parent MagIC sample name")
        self.sample_name.setPlaceholderText("e.g. MANUAL_SAMPLE")

        self.operator = QtWidgets.QLineEdit("operator")
        self.operator.setAccessibleName("Operator name")
        self.operator.setAccessibleDescription("Operator initials or name recorded in output files")
        self.operator.setPlaceholderText("e.g. operator")

        self.site = QtWidgets.QLineEdit("SITE01")
        self.site.setAccessibleName("Site name")
        self.site.setAccessibleDescription("MagIC site identifier")
        self.site.setPlaceholderText("e.g. SITE01")

        self.location = QtWidgets.QLineEdit("RAPID-LAB")
        self.location.setAccessibleName("Location name")
        self.location.setAccessibleDescription("Laboratory or field location identifier")
        self.location.setPlaceholderText("e.g. RAPID-LAB")

        fields = (
            (0, 0, 1, "Specimen name", self.specimen_name),
            (0, 1, 1, "Sample", self.sample_name),
            (0, 2, 1, "Operator", self.operator),
            (1, 0, 1, "Site", self.site),
            (1, 1, 2, "Location", self.location),
        )
        for row_idx, col_idx, col_span, text, widget in fields:
            cell = QtWidgets.QVBoxLayout()
            cell.setContentsMargins(0, 0, 0, 0)
            cell.setSpacing(2)
            lbl = QtWidgets.QLabel(text)
            lbl.setObjectName("fieldLabel")
            lbl.setBuddy(widget)
            cell.addWidget(lbl)
            cell.addWidget(widget)
            spec_grid.addLayout(cell, row_idx, col_idx, 1, col_span)

        spec_vl.addLayout(spec_grid)
        body_layout.addWidget(spec_panel)

        # Group 2: Step Sequence & Output Folder
        seq_panel = QtWidgets.QFrame()
        seq_panel.setObjectName("subPanel")
        seq_vl = QtWidgets.QVBoxLayout(seq_panel)
        seq_vl.setContentsMargins(10, 8, 10, 9)
        seq_vl.setSpacing(5)

        seq_title = QtWidgets.QLabel("Sequence & Output Destination")
        seq_title.setObjectName("subTitle")
        seq_vl.addWidget(seq_title)

        labels_lbl = QtWidgets.QLabel("Step labels (comma-separated)")
        labels_lbl.setObjectName("fieldLabel")
        self.labels = QtWidgets.QLineEdit("NRM,AF20,AF50,TT300")
        self.labels.setAccessibleName("Step labels, comma-separated")
        self.labels.setAccessibleDescription(
            "Comma-separated demagnetization or treatment step labels such as NRM, AF20, AF50, TT300"
        )
        self.labels.setPlaceholderText("NRM,AF20,AF50,TT300")
        labels_lbl.setBuddy(self.labels)
        seq_vl.addWidget(labels_lbl)
        seq_vl.addWidget(self.labels)

        out_lbl = QtWidgets.QLabel("Output folder")
        out_lbl.setObjectName("fieldLabel")
        self.output_dir = QtWidgets.QLineEdit(str(Path.cwd() / "manual_measure_output"))
        self.output_dir.setAccessibleName("Output folder path")
        self.output_dir.setAccessibleDescription("Directory where simulated specimen measurement files are written")
        out_lbl.setBuddy(self.output_dir)
        seq_vl.addWidget(out_lbl)

        out_row = QtWidgets.QHBoxLayout()
        out_row.setContentsMargins(0, 0, 0, 0)
        out_row.setSpacing(7)
        out_row.addWidget(self.output_dir, 1)
        self._browse_btn = QtWidgets.QPushButton("Browse")
        self._browse_btn.setAccessibleName("Browse output folder")
        self._browse_btn.setToolTip("Select the output directory for measurement files")
        self._browse_btn.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self._browse_btn.clicked.connect(self._browse_output)
        out_row.addWidget(self._browse_btn)
        seq_vl.addLayout(out_row)

        body_layout.addWidget(seq_panel)

        # Group 3: Read-only fixed SpecimenMeta defaults with clear units
        meta_strip = QtWidgets.QFrame()
        meta_strip.setObjectName("metaStrip")
        meta_grid = QtWidgets.QGridLayout(meta_strip)
        meta_grid.setContentsMargins(10, 7, 10, 7)
        meta_grid.setHorizontalSpacing(12)
        meta_grid.setVerticalSpacing(3)
        meta_grid.setColumnStretch(1, 1)
        meta_grid.setColumnStretch(3, 1)

        meta_hdr = QtWidgets.QLabel("FIXED HARNESS METADATA DEFAULTS (READ-ONLY)")
        meta_hdr.setObjectName("sectionEyebrow")
        meta_grid.addWidget(meta_hdr, 0, 0, 1, 4)

        defaults = (
            (1, 0, "Volume", "1.0 cm³"),
            (1, 2, "Core strike / dip", "0.0° / 90.0°"),
            (2, 0, "Bedding strike / dip", "0.0° / 0.0°"),
            (2, 2, "Holder check", "Holder · NRM (1 step)"),
        )
        for row_idx, col_idx, key, val in defaults:
            k_lbl = QtWidgets.QLabel(key)
            k_lbl.setObjectName("metaKey")
            v_lbl = QtWidgets.QLabel(val)
            v_lbl.setObjectName("metaValue")
            meta_grid.addWidget(k_lbl, row_idx, col_idx)
            meta_grid.addWidget(v_lbl, row_idx, col_idx + 1)

        body_layout.addWidget(meta_strip)
        body_layout.addStretch(1)

        scroll.setWidget(scroll_body)
        outer.addWidget(scroll, 1)

        apply_glass_shadow(card, blur=24, offset_y=5, alpha=26)
        return card

    def _build_actions_card(self) -> QtWidgets.QFrame:
        card = QtWidgets.QFrame()
        card.setObjectName("actionsCard")
        hl = QtWidgets.QHBoxLayout(card)
        hl.setContentsMargins(14, 9, 14, 9)
        hl.setSpacing(9)

        self.measure_holder_btn = QtWidgets.QPushButton("Measure Holder")
        self.measure_holder_btn.setObjectName("secondaryTint")
        self.measure_holder_btn.setAccessibleName("Measure Holder")
        self.measure_holder_btn.setAccessibleDescription("Start a single NRM step measurement for the sample holder")
        self.measure_holder_btn.setToolTip("Run a single-step NRM check with specimen name 'Holder'")
        self.measure_holder_btn.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.measure_holder_btn.clicked.connect(self._measure_holder)

        self.measure_sample_btn = QtWidgets.QPushButton("Run Manual Sample Workflow")
        self.measure_sample_btn.setObjectName("accent")
        self.measure_sample_btn.setAccessibleName("Run Manual Sample Workflow")
        self.measure_sample_btn.setAccessibleDescription(
            "Start the manual specimen measurement workflow using the configured specimen name and step labels"
        )
        self.measure_sample_btn.setToolTip("Run the configured specimen through all listed treatment steps")
        self.measure_sample_btn.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.measure_sample_btn.clicked.connect(self._measure_sample)

        div1 = QtWidgets.QFrame()
        div1.setObjectName("vDivider")
        div1.setFixedHeight(22)

        self.pause_btn = QtWidgets.QPushButton("Pause")
        self.pause_btn.setAccessibleName("Pause active run")
        self.pause_btn.setToolTip("Pause the active measurement worker between steps")
        self.pause_btn.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.pause_btn.clicked.connect(self._pause)

        self.resume_btn = QtWidgets.QPushButton("Resume")
        self.resume_btn.setAccessibleName("Resume paused run")
        self.resume_btn.setToolTip("Resume a paused measurement worker")
        self.resume_btn.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.resume_btn.clicked.connect(self._resume)

        self.halt_btn = QtWidgets.QPushButton("Halt")
        self.halt_btn.setObjectName("dangerHalt")
        self.halt_btn.setMinimumWidth(116)
        self.halt_btn.setAccessibleName("Halt active measurement run")
        self.halt_btn.setToolTip("Request a halt for the active measurement run")
        self.halt_btn.setCursor(QtCore.Qt.CursorShape.PointingHandCursor)
        self.halt_btn.clicked.connect(self._halt)

        hl.addWidget(self.measure_holder_btn)
        hl.addWidget(self.measure_sample_btn)
        hl.addWidget(div1)
        hl.addWidget(self.pause_btn)
        hl.addWidget(self.resume_btn)
        hl.addStretch(1)
        hl.addWidget(self.halt_btn)

        apply_glass_shadow(card, blur=24, offset_y=5, alpha=26)
        return card

    def _build_log_card(self) -> QtWidgets.QFrame:
        card = QtWidgets.QFrame()
        card.setObjectName("card")
        vl = QtWidgets.QVBoxLayout(card)
        vl.setContentsMargins(13, 10, 13, 10)
        vl.setSpacing(8)

        vl.addLayout(self._make_card_header("DIAGNOSTIC TRANSCRIPT", "Run log"))

        self.log = QtWidgets.QPlainTextEdit()
        self.log.setObjectName("console")
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(170)
        self.log.setAccessibleName("Run log")
        self.log.setAccessibleDescription(
            "Timestamped transcript of workflow starts, step results, pause/resume actions, and errors"
        )
        self.log.setPlaceholderText(
            "Step start events, dipole moments (emu), susceptibility readings, and workflow status will appear here."
        )
        console_pal = self.log.palette()
        console_pal.setColor(QtGui.QPalette.ColorRole.PlaceholderText, QtGui.QColor("#c8b6ad"))
        self.log.setPalette(console_pal)
        vl.addWidget(self.log, 1)

        footer_hint = QtWidgets.QLabel(
            "Local clock timestamps (HH:MM:SS) · Moment reported in emu · Simulated output written to Output folder"
        )
        footer_hint.setObjectName("hint")
        footer_hint.setWordWrap(True)
        vl.addWidget(footer_hint)

        apply_glass_shadow(card, blur=24, offset_y=5, alpha=26)
        return card

    def _configure_tab_order(self) -> None:
        ordered: list[QtWidgets.QWidget] = [
            self.specimen_name,
            self.sample_name,
            self.operator,
            self.site,
            self.location,
            self.output_dir,
            self._browse_btn,
            self.labels,
            self.measure_holder_btn,
            self.measure_sample_btn,
            self.pause_btn,
            self.resume_btn,
            self.halt_btn,
            self.log,
        ]
        for prev_widget, next_widget in zip(ordered, ordered[1:]):
            self.setTabOrder(prev_widget, next_widget)

    def _append(self, text: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log.appendPlainText(f"[{stamp}] {text}")

    def _browse_output(self) -> None:
        path = QtWidgets.QFileDialog.getExistingDirectory(self, "Select output folder", self.output_dir.text().strip())
        if path:
            self.output_dir.setText(path)

    def _meta(self, specimen_name: str) -> SpecimenMeta:
        return SpecimenMeta(
            name=specimen_name,
            comment="Generated by Manual Measurement Harness",
            core_plate_strike=0.0,
            core_plate_dip=90.0,
            bedding_strike=0.0,
            bedding_dip=0.0,
            volume=1.0,
            sample=self.sample_name.text().strip(),
            site=self.site.text().strip(),
            location=self.location.text().strip(),
        )

    def _start_worker(self, meta: SpecimenMeta, labels: list[str]) -> None:
        if self._closing:
            return
        if self._worker is not None and self._worker.isRunning():
            QtWidgets.QMessageBox.warning(self, "Workflow Busy", "A run is already active.")
            return

        output_dir = Path(self.output_dir.text().strip() or ".")
        output_dir.mkdir(parents=True, exist_ok=True)

        self._worker = MeasurementWorker(
            meta=meta,
            labels=labels,
            output_dir=output_dir,
            backend=NoCommBackend(),
            operator=self.operator.text().strip(),
            parent=self,
        )
        self._worker.step_started.connect(self._on_step_started)
        self._worker.step_complete.connect(self._on_step_complete)
        self._worker.error_occurred.connect(self._on_error)
        self._worker.run_finished.connect(self._on_finished)
        self._worker.finished.connect(self._thread_finished)
        self._worker.start()
        self._append(f"Started run for {meta.name} with {len(labels)} steps.")

    def _measure_holder(self) -> None:
        self._start_worker(self._meta("Holder"), ["NRM"])

    def _measure_sample(self) -> None:
        specimen_name = self.specimen_name.text().strip()
        if not specimen_name:
            QtWidgets.QMessageBox.warning(self, "Missing Specimen", "Enter a specimen name.")
            return
        labels = [part.strip().upper() for part in self.labels.text().split(",") if part.strip()]
        if not labels:
            QtWidgets.QMessageBox.warning(self, "Missing Steps", "Provide at least one step label.")
            return
        self._start_worker(self._meta(specimen_name), labels)

    def _pause(self) -> None:
        if self._worker and self._worker.isRunning():
            self._worker.pause()
            self._append("Paused run.")

    def _resume(self) -> None:
        if self._worker and self._worker.isRunning():
            self._worker.resume()
            self._append("Resumed run.")

    def _halt(self) -> None:
        if self._worker and self._worker.isRunning():
            self._worker.halt()
            self._append("Halt requested.")

    @QtCore.Slot(int, str)
    def _on_step_started(self, index: int, label: str) -> None:
        self._append(f"Step {index + 1} started: {label}")

    @QtCore.Slot(object)
    def _on_step_complete(self, result: StepResult) -> None:
        self._append(
            f"Step complete: {result.step.demag_label}; M={result.step.moment:.3e} emu; susc={result.susceptibility:.3e}"
        )

    @QtCore.Slot(str)
    def _on_error(self, message: str) -> None:
        self._append(f"ERROR: {message}")

    @QtCore.Slot(bool)
    def _on_finished(self, aborted: bool) -> None:
        status = "aborted" if aborted else "completed"
        self._append(f"Run {status}.")

    @QtCore.Slot()
    def _thread_finished(self) -> None:
        if self._closing:
            self.close()

    def closeEvent(self, event: QtGui.QCloseEvent) -> None:
        if self._worker is not None and self._worker.isRunning():
            self._closing = True
            self._worker.halt()
            self.statusBar().showMessage("Stopping the simulated run and saving its files.")
            self._worker.wait(500)
            event.ignore()
            return
        self.statusBar().showMessage("Simulated run stopped.")
        super().closeEvent(event)


def main() -> int:
    app = QtWidgets.QApplication(sys.argv)
    apply_window_bounds_guard(app)
    apply_glassmorphism_theme(app)
    assets_dir = Path(__file__).resolve().parent.parent / "assets"
    set_app_icon(app, "manual_measurement_harness_icon.png", assets_dir)
    window = MainWindow()
    set_app_icon(window, "manual_measurement_harness_icon.png", assets_dir)
    window.show()
    return app.exec()
