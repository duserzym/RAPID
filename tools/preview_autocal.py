"""Render automated calibration frontend states to PNGs using only fakes and our own widgets."""
from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
import sys
import time

ROOT = Path(__file__).resolve().parents[1]
for path in (
    ROOT / "RapidPy" / "rapid_main",
    ROOT / "RapidPy" / "rapid_main" / "tests",
    ROOT / "RapidPy",
):
    text = str(path)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtWidgets

from rapid_main.autocal import (
    Activity,
    MeterChoice,
    Mode,
    ProcedureId,
    Quality,
    RunEvent,
    RunState,
    Stage,
    SweepRequest,
)
from rapid_main.glass_theme import (
    GlassBackdrop,
    apply_macos_glass_theme,
    apply_main_glass_theme,
)
from rapid_main.panels.automated_calibration import AutomatedCalibrationPanel
from rapidpy_common.ui import apply_liquid_glass_theme
from test_autocal_surface import FakeCalibrationService, _sample_active_curve


OUT_DIR = ROOT / "build" / "autocal_preview"


def _wrap_in_backdrop(panel: AutomatedCalibrationPanel) -> GlassBackdrop:
    backdrop = GlassBackdrop()
    backdrop.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    layout = QtWidgets.QVBoxLayout(backdrop)
    layout.setContentsMargins(16, 16, 16, 16)
    layout.setSpacing(0)
    layout.addWidget(panel)
    return backdrop


def _capture(widget: QtWidgets.QWidget, path: Path, width: int = 980, height: int = 860) -> None:
    widget.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    widget.show()
    QtWidgets.QApplication.processEvents()
    widget.resize(width, height)
    QtWidgets.QApplication.processEvents()
    time.sleep(0.05)
    QtWidgets.QApplication.processEvents()
    pixmap = widget.grab()
    path.parent.mkdir(parents=True, exist_ok=True)
    pixmap.save(str(path))
    widget.hide()
    widget.deleteLater()
    QtWidgets.QApplication.processEvents()


def render_prepare() -> Path:
    svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.PASS)
    panel = AutomatedCalibrationPanel(svc)
    panel.meter_combo.setCurrentIndex(1)  # Hirst 908A (serial)
    panel.serial_port_combo.setCurrentIndex(3)  # COM3
    panel.probe_id_edit.setText("Hirst-AF-01")
    panel.include_down_check.setChecked(True)
    backdrop = _wrap_in_backdrop(panel)
    target = OUT_DIR / "01_prepare.png"
    _capture(backdrop, target, width=972, height=760)
    return target


def render_mid_sweep() -> Path:
    svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.PASS)
    panel = AutomatedCalibrationPanel(svc)
    panel.meter_combo.setCurrentIndex(1)
    panel.serial_port_combo.setCurrentIndex(3)
    panel.probe_id_edit.setText("Hirst-AF-01")
    panel.include_down_check.setChecked(True)
    plan = panel._current_plan
    assert plan is not None

    # Populate mid-sweep state (3 UP points committed, cooling during point 4 repeat 2)
    committed = []
    for pt in plan.points[:3]:
        pr, _ = svc.build_point_and_attempts(plan, pt)
        committed.append(pr)

    panel._sweep_plan = plan
    panel._sweep_points = committed
    panel._sweep_current_point = 4
    panel._sweep_total_points = len(plan.points)
    panel._sweep_state = RunState.RUNNING
    panel.sweep_frozen_label.setText(
        f"AF coil curve · Axial (Z) · LIVE · Hirst 908A COM3 · Probe Hirst-AF-01 · Cap {plan.field_limit_mT:.3g} mT"
    )
    panel.plots.update_data(plan.active, committed, None, verifies=False)
    panel._set_stage(Stage.SWEEP, force=True)
    panel.stop_btn.setEnabled(True)
    panel._render_progress_event(
        RunEvent(
            run_id="preview-sweep-001",
            sequence=12,
            utc=datetime.now(timezone.utc).isoformat(),
            stage=Stage.SWEEP,
            state=RunState.RUNNING,
            point_index=4,
            total_points=len(plan.points),
            repeat_index=2,
            repeat_total=plan.request.repeats,
            activity=Activity.COOLING,
            remaining_s=14.0,
            text="Cooling · 14 s",
            point=None,
            report=None,
        )
    )
    backdrop = _wrap_in_backdrop(panel)
    target = OUT_DIR / "02_mid_sweep.png"
    _capture(backdrop, target, width=972, height=760)
    return target


def render_review_warn() -> Path:
    svc = FakeCalibrationService(active_curve=_sample_active_curve(), outcome_quality=Quality.WARN)
    panel = AutomatedCalibrationPanel(svc)
    panel.meter_combo.setCurrentIndex(1)
    panel.serial_port_combo.setCurrentIndex(3)
    panel.probe_id_edit.setText("Hirst-AF-01")
    panel.include_down_check.setChecked(True)
    plan = panel._current_plan
    assert plan is not None

    cid = svc.mount_challenge(plan)
    from rapid_main.autocal import MountConfirmation
    import threading

    conf = MountConfirmation(
        challenge_id=cid,
        operator=plan.operator,
        plan_sha256=plan.plan_sha256,
        confirmed_utc=datetime.now(timezone.utc).isoformat(),
        probe_id="Hirst-AF-01",
        probe_mounted_aligned=True,
        cooling_active=True,
        work_area_clear=True,
    )
    report = svc.run(plan, conf, cancel=threading.Event(), emit=lambda _ev: None)
    panel._current_report = report
    panel._refresh_procedures()
    panel._refresh_records()
    panel._render_review_stage(report)
    panel._set_stage(Stage.REVIEW, force=True)
    panel.points_table.selectRow(0)
    panel._show_repeat_details(open_drawer=True)

    backdrop = _wrap_in_backdrop(panel)
    target = OUT_DIR / "03_review_warn.png"
    _capture(backdrop, target, width=972, height=1520)
    return target


def render_recovery_required() -> Path:
    svc = FakeCalibrationService(
        active_curve=_sample_active_curve(),
        recovery_required=True,
        station_reason="Unfinished AF ramp detected in station safety store. Verify ADwin outputs zero and motors stopped.",
    )
    panel = AutomatedCalibrationPanel(svc)
    panel.meter_combo.setCurrentIndex(1)
    panel.serial_port_combo.setCurrentIndex(3)
    panel.probe_id_edit.setText("Hirst-AF-01")
    backdrop = _wrap_in_backdrop(panel)
    target = OUT_DIR / "04_recovery_required.png"
    _capture(backdrop, target, width=972, height=780)
    return target


def main() -> int:
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
    apply_liquid_glass_theme(app)
    apply_main_glass_theme(app)
    apply_macos_glass_theme(app)

    outputs = [
        render_prepare(),
        render_mid_sweep(),
        render_review_warn(),
        render_recovery_required(),
    ]
    for out in outputs:
        print(f"RENDERED={out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
