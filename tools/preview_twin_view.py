"""Render deterministic previews of the desktop digital twin card and full page.

Builds only our own twin widgets with WA_DontShowOnScreen against make_twin_view
fixtures (no devices, no rapid_main window launch). Outputs PNGs under
build/twin_preview/.
"""
from __future__ import annotations

from dataclasses import replace
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "RapidPy" / "rapid_main"))
sys.path.insert(0, str(ROOT / "RapidPy"))

from PySide6 import QtCore, QtGui, QtWidgets

from rapid_main.glass_theme import apply_macos_glass_theme, apply_main_glass_theme
from rapid_main.panels.twin_page import InstrumentTwinPage, TwinCompactCard
from rapid_main.panels.twin_presenter import TwinPresenter
from rapid_main.twin.model import (
    Axis,
    AxisSample,
    AxisTrack,
    ChangerReading,
    FieldKind,
    FieldPhase,
    FieldReading,
    MotionPhase,
    MoveIntent,
    MoveMode,
    PickupPoint,
    Provenance,
    Source,
    SquidEvent,
    SquidEventKind,
    SquidReading,
    Stamp,
    SusceptibilityReading,
    TwinSnapshot,
    TwinView,
    VacuumReading,
    ValueKind,
    WorkflowReading,
)
from rapid_main.twin.physics import pickup_curve, render_state
from rapid_main.twin.simulation import make_twin_view


OUTPUT_DIR = ROOT / "build" / "twin_preview"


class _StaticReader:
    def __init__(self, snapshot: TwinSnapshot) -> None:
        self._snapshot = snapshot

    def snapshot(self) -> TwinSnapshot:
        return self._snapshot


def _build_scenarios() -> list[tuple[str, TwinView, float, bool]]:
    """Return list of (name, TwinView, now_s, dark_mode) preview fixtures."""
    now_s = 10.0
    base_live = make_twin_view("live", now_s=now_s)
    base_snap = base_live.snapshot
    base_sim = make_twin_view("simulated", now_s=now_s)

    def _stamp(seq: int, t_s: float, *, source=Source.DIAGNOSTIC, prov=Provenance.LIVE, kind=ValueKind.OBSERVED):
        return Stamp(1, source, "preview", seq, t_s, prov, kind)

    # 1. Idle: parked at LOAD (-5 cm), stopped, fields off verified, no alarms.
    idle_axes = tuple(
        AxisTrack(
            Axis.LIFT,
            last=AxisSample(_stamp(10, now_s - 0.3), Axis.LIFT, -490.0, MotionPhase.STOPPED, homed=True),
        )
        if tr.axis is Axis.LIFT
        else (
            AxisTrack(
                Axis.TURN,
                last=AxisSample(_stamp(11, now_s - 0.3), Axis.TURN, 0.0, MotionPhase.STOPPED, homed=True),
            )
            if tr.axis is Axis.TURN
            else tr
        )
        for tr in base_snap.axes
    )
    idle_snap = replace(
        base_snap,
        revision=2,
        axes=idle_axes,
        fields=(
            FieldReading(
                _stamp(12, now_s - 1.2, source=Source.AF),
                FieldKind.AF_AXIAL,
                FieldPhase.OFF,
                "1:preview:idle",
                output_off_verified=True,
                ok=True,
            ),
        ),
        changer=ChangerReading(
            _stamp(13, now_s - 0.5, source=Source.CHANGER),
            requested_slot=14,
            observed_slot=14,
            original_slot=14,
            specimen_held=False,
            reference_verified=True,
            transfer_phase="idle",
        ),
        vacuum=VacuumReading(
            _stamp(14, now_s - 0.4, source=Source.VACUUM),
            connected=True,
            pump_on=True,
            valve_connected=True,
            pressure_mtorr=4.2,
        ),
        workflow=WorkflowReading(
            _stamp(15, now_s - 0.3, source=Source.WORKFLOW),
            sample_id="Core-04A",
            step_index=0,
            step_count=6,
            label="Ready",
            phase="idle",
            confirmed=True,
            cup=14,
        ),
        susceptibility=SusceptibilityReading(
            _stamp(16, now_s - 2.0, source=Source.SUSCEPTIBILITY),
            phase="measured",
            scaled_raw=0.0041,
            corrected_cgs=1.84e-5,
            reported_units="emu/Oe",
            ok=True,
        ),
    )
    idle_view = render_state(idle_snap, now_s=now_s)

    # 2. Lift moving: smooth downward motion toward SQUID (-30 cm) with velocity & target ghost.
    moving_axes = tuple(
        AxisTrack(
            Axis.LIFT,
            previous=AxisSample(_stamp(20, now_s - 0.35), Axis.LIFT, -1100.0, MotionPhase.MOVING, operation_id="1:preview:mv"),
            last=AxisSample(_stamp(21, now_s - 0.10), Axis.LIFT, -1350.0, MotionPhase.MOVING, operation_id="1:preview:mv"),
            intent=MoveIntent(
                _stamp(19, now_s - 0.50, kind=ValueKind.REQUESTED),
                Axis.LIFT,
                "1:preview:mv",
                start_raw=-500.0,
                target_raw=-3000.0,
                command_raw=-3000.0,
                move_mode=MoveMode.ABSOLUTE,
            ),
        )
        if tr.axis is Axis.LIFT
        else (
            AxisTrack(
                Axis.TURN,
                last=AxisSample(_stamp(22, now_s - 0.15), Axis.TURN, -10800.0, MotionPhase.STOPPED),
            )
            if tr.axis is Axis.TURN
            else tr
        )
        for tr in base_snap.axes
    )
    moving_snap = replace(
        base_snap,
        revision=3,
        axes=moving_axes,
        fields=(),
        changer=ChangerReading(
            _stamp(23, now_s - 0.2, source=Source.CHANGER),
            requested_slot=28,
            observed_slot=46,
            original_slot=28,
            specimen_held=True,
            reference_verified=True,
            transfer_phase="moving_to_squid",
        ),
        workflow=WorkflowReading(
            _stamp(24, now_s - 0.15, source=Source.WORKFLOW),
            sample_id="Basalt-12B",
            step_index=2,
            step_count=8,
            label="NRM -> SQUID",
            phase="positioning",
            confirmed=True,
            cup=28,
        ),
    )
    moving_view = render_state(moving_snap, now_s=now_s)

    # 3. AF coil energized mid-ramp (directly from make_twin_view("live") mid-ramp at hold/up).
    af_view = make_twin_view("live", now_s=10.35)

    # 4. SQUID reading: specimen centered at SQUID (-30 cm), rotating 135 deg, with observed + modelled pickup curve.
    squid_axes = tuple(
        AxisTrack(
            Axis.LIFT,
            last=AxisSample(_stamp(40, now_s - 0.2), Axis.LIFT, -2950.0, MotionPhase.STOPPED, homed=True),
        )
        if tr.axis is Axis.LIFT
        else (
            AxisTrack(
                Axis.TURN,
                last=AxisSample(_stamp(41, now_s - 0.2), Axis.TURN, -16200.0, MotionPhase.STOPPED, homed=True),
            )
            if tr.axis is Axis.TURN
            else tr
        )
        for tr in base_snap.axes
    )
    sample_zs = tuple(-33.0 + 0.5 * i for i in range(13))
    obs_pts = tuple(
        PickupPoint(z, now_s - 0.4, (m[0] * 1.03, m[1] * 0.97, m[2] * 1.01), ValueKind.OBSERVED, Provenance.LIVE)
        for z, m in pickup_curve(sample_zs, center_cm=-30.0, radius_cm=1.0, moment_emu=(1.4e-6, -2.1e-6, 3.6e-6), turn_deg=135.0)
    )
    squid_snap = replace(
        base_snap,
        revision=4,
        axes=squid_axes,
        fields=(
            FieldReading(
                _stamp(42, now_s - 2.0, source=Source.AF),
                FieldKind.AF_AXIAL,
                FieldPhase.OFF,
                "1:preview:sq",
                output_off_verified=True,
                ok=True,
            ),
        ),
        squid=SquidReading(
            _stamp(43, now_s - 0.15, source=Source.SQUID),
            latch_id="L-104",
            role="measurement",
            range_label="1x",
            counts=(1204.0, -1840.0, 3112.0),
            dvm_v=(0.142, -0.218, 0.365),
            moment_emu=(1.4e-6, -2.1e-6, 3.6e-6),
            angle_deg=135.0,
        ),
        pickup_observed=obs_pts,
        susceptibility=SusceptibilityReading(
            _stamp(44, now_s - 3.5, source=Source.SUSCEPTIBILITY),
            phase="measured",
            scaled_raw=0.0088,
            corrected_cgs=4.12e-5,
            reported_units="emu/Oe",
            ok=True,
        ),
        workflow=WorkflowReading(
            _stamp(45, now_s - 0.15, source=Source.WORKFLOW),
            sample_id="Basalt-12B",
            step_index=3,
            step_count=8,
            label="AF 15 mT Meas",
            phase="measuring",
            confirmed=True,
            cup=28,
        ),
    )
    squid_view = render_state(squid_snap, now_s=now_s)

    # 5. Alarm: vacuum fault + SQUID discontinuity + stale lift.
    stale_view = make_twin_view("stale", now_s=now_s)
    alarm_snap = replace(
        stale_view.snapshot,
        revision=5,
        vacuum=VacuumReading(
            _stamp(50, now_s - 0.3, source=Source.VACUUM),
            connected=True,
            pump_on=False,
            valve_connected=False,
            pressure_mtorr=980.0,
            fault=True,
            detail="Vacuum interlock tripped at 980 mTorr",
        ),
        squid_events=(
            SquidEvent(
                _stamp(51, now_s - 0.5, source=Source.SQUID),
                SquidEventKind.DISCONTINUITY,
                axis="Z",
                detail="Flux count discontinuity on Z axis",
            ),
        ),
        workflow=WorkflowReading(
            _stamp(52, now_s - 0.2, source=Source.WORKFLOW),
            sample_id="Basalt-12B",
            step_index=3,
            step_count=8,
            label="Paused on fault",
            phase="error",
            confirmed=True,
            cup=28,
            detail="Vacuum interlock halted sequence",
        ),
    )
    alarm_view = render_state(alarm_snap, now_s=now_s)

    # 6. Simulated: directly from make_twin_view("simulated").
    return [
        ("idle", idle_view, now_s, False),
        ("lift_moving", moving_view, now_s, False),
        ("af_energized", af_view, 10.35, False),
        ("squid_reading", squid_view, now_s, False),
        ("alarm", alarm_view, now_s, False),
        ("simulated", base_sim, now_s, False),
        ("dark_af", af_view, 10.35, True),
    ]


def _make_dark_palette() -> QtGui.QPalette:
    pal = QtGui.QPalette()
    pal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#1B1E26"))
    pal.setColor(QtGui.QPalette.ColorRole.WindowText, QtGui.QColor("#F4EEF0"))
    pal.setColor(QtGui.QPalette.ColorRole.Base, QtGui.QColor("#20242D"))
    pal.setColor(QtGui.QPalette.ColorRole.Text, QtGui.QColor("#F4EEF0"))
    return pal


def _make_light_palette() -> QtGui.QPalette:
    pal = QtGui.QPalette()
    pal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#F7ECEA"))
    pal.setColor(QtGui.QPalette.ColorRole.WindowText, QtGui.QColor("#261E21"))
    pal.setColor(QtGui.QPalette.ColorRole.Base, QtGui.QColor("#FFFFFF"))
    pal.setColor(QtGui.QPalette.ColorRole.Text, QtGui.QColor("#261E21"))
    return pal


def _grab_widget(widget: QtWidgets.QWidget, size: QtCore.QSize, out_path: Path, app: QtWidgets.QApplication) -> None:
    widget.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    widget.show()
    app.processEvents()
    widget.resize(size)
    app.processEvents()
    app.processEvents()
    pixmap = widget.grab()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    ok = pixmap.save(str(out_path))
    if not ok:
        raise RuntimeError(f"Failed to save preview image: {out_path}")


def main() -> int:
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
    apply_main_glass_theme(app)
    apply_macos_glass_theme(app)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    saved: list[Path] = []

    for name, view, now_s, dark in _build_scenarios():
        palette = _make_dark_palette() if dark else _make_light_palette()
        app.setPalette(palette)
        presenter = TwinPresenter(None, now=lambda t=now_s: t)
        presenter.set_fixture_view(view, now_s=now_s)

        card = TwinCompactCard(presenter)
        card.setPalette(palette)
        card.setAutoFillBackground(True)
        card_path = OUTPUT_DIR / f"card_{name}.png"
        _grab_widget(card, QtCore.QSize(680, 124), card_path, app)
        saved.append(card_path)
        card.close()
        card.deleteLater()

        page = InstrumentTwinPage(presenter)
        page.setPalette(palette)
        page_path = OUTPUT_DIR / f"page_{name}.png"
        _grab_widget(page, QtCore.QSize(1080, 720), page_path, app)
        saved.append(page_path)
        page.close()
        page.deleteLater()
        app.processEvents()

    for path in saved:
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
