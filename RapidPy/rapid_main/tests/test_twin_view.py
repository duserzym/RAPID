"""Offscreen GUI, visual, accessibility, and baseline integration tests for the digital twin."""
from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from rapid_main.config import AppConfig
from rapid_main.instrument_monitor import InstrumentMonitor
from rapid_main.panels.instrument_monitor import InstrumentMonitorPanel
from rapid_main.panels.twin_cutaway import (
    ChangerInsetWidget,
    TwinCutawayWidget,
    build_cutaway_transform,
    contrast_ratio,
    resolve_twin_palette,
    stagger_callouts,
)
from rapid_main.panels.twin_page import InstrumentTwinPage, TwinCompactCard
from rapid_main.panels.twin_presenter import (
    ANIMATING_INTERVAL_MS,
    IDLE_INTERVAL_MS,
    TwinPresenter,
)
from rapid_main.twin.model import (
    Axis,
    AxisSample,
    AxisTrack,
    ChangerGeometry,
    ChangerKind,
    ChangerReading,
    FieldKind,
    FieldPhase,
    FieldReading,
    GeometryIssue,
    Mode,
    MotionPhase,
    MoveIntent,
    MoveMode,
    Provenance,
    Source,
    Stamp,
    StationKind,
    TwinSnapshot,
    ValueKind,
    VacuumReading,
    WorkflowReading,
)
from rapid_main.twin.physics import render_state
from rapid_main.twin.simulation import make_twin_view


class InMemoryTwinReader:
    """Deterministic in-memory TwinReader fixture for FRONTEND tests."""

    def __init__(self, snapshot: TwinSnapshot) -> None:
        self._snapshot = snapshot

    def set_snapshot(self, snapshot: TwinSnapshot) -> None:
        self._snapshot = snapshot

    def snapshot(self) -> TwinSnapshot:
        return self._snapshot


class FakeClock:
    def __init__(self, start_s: float = 10.0) -> None:
        self.now_s = float(start_s)

    def __call__(self) -> float:
        return self.now_s

    def advance(self, dt_s: float) -> float:
        self.now_s += dt_s
        return self.now_s


def _light_palette() -> QtGui.QPalette:
    pal = QtGui.QPalette()
    pal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#F7ECEA"))
    pal.setColor(QtGui.QPalette.ColorRole.WindowText, QtGui.QColor("#261E21"))
    pal.setColor(QtGui.QPalette.ColorRole.Base, QtGui.QColor("#FFFFFF"))
    return pal


def _dark_palette() -> QtGui.QPalette:
    pal = QtGui.QPalette()
    pal.setColor(QtGui.QPalette.ColorRole.Window, QtGui.QColor("#1B1E26"))
    pal.setColor(QtGui.QPalette.ColorRole.WindowText, QtGui.QColor("#F4EEF0"))
    pal.setColor(QtGui.QPalette.ColorRole.Base, QtGui.QColor("#20242D"))
    return pal


class TwinViewTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def _cleanup(self, *widgets: QtWidgets.QWidget) -> None:
        for w in widgets:
            try:
                w.close()
                w.deleteLater()
            except RuntimeError:
                pass
        self.app.processEvents()

    def test_all_fixture_cases_render_cleanly_in_light_dark_and_dpr(self) -> None:
        for case in ("live", "simulated", "no_data", "stale", "uncalibrated"):
            view = make_twin_view(case, now_s=10.0)
            clock = FakeClock(10.0)
            presenter = TwinPresenter(InMemoryTwinReader(view.snapshot), now=clock)
            card = TwinCompactCard(presenter)
            page = InstrumentTwinPage(presenter)
            try:
                for dark, palette in ((False, _light_palette()), (True, _dark_palette())):
                    card.setPalette(palette)
                    page.setPalette(palette)
                    card.resize(680, 116)
                    page.resize(1080, 720)
                    card.show()
                    page.show()
                    self.app.processEvents()

                    self.assertFalse(card.grab().isNull(), f"{case} card grab null (dark={dark})")
                    self.assertFalse(page.grab().isNull(), f"{case} page grab null (dark={dark})")

                    # Verify DPR 2 rasterization on cutaway widget.
                    img_dpr2 = QtGui.QImage(640, 640, QtGui.QImage.Format.Format_ARGB32_Premultiplied)
                    img_dpr2.setDevicePixelRatio(2.0)
                    img_dpr2.fill(QtCore.Qt.GlobalColor.transparent)
                    page.cutaway.render(img_dpr2)
                    self.assertFalse(img_dpr2.isNull())

                if case == "simulated":
                    self.assertTrue(card.sim_badge.isVisible())
                    self.assertTrue(page.sim_badge.isVisible())
                    self.assertIn("SIMULATED", card.meta_label.text())
                elif case == "no_data":
                    self.assertIn("—", card.lift_label.text())
                    self.assertEqual(card.lift_label.accessibleDescription(), "No data")
                    self.assertEqual(page.lift_readout.text(), "Lift: —")
                    self.assertEqual(page.af_axial_readout.text(), "AF Axial: —")
                    self.assertEqual(page.field_trace.last_vertex_counts, ())
                elif case == "stale":
                    self.assertIn("Stale", card.meta_label.text())
                    self.assertIn("Stale", page.motion_card.badge_label.text())
                    # Stale field must produce zero glow.
                    af_view = page.cutaway._field_glow_strength(view.fields[0], view)
                    self.assertEqual(af_view[0], 0.0)
                elif case == "uncalibrated":
                    self.assertIn("Geometry uncalibrated", page.subtitle_label.text())
                    tr = page.cutaway.last_transform
                    self.assertIsNotNone(tr)
                    self.assertFalse(tr.calibrated)
                    self.assertEqual(tr.ruler_ticks(), ())
            finally:
                self._cleanup(page, card)

    def test_station_centers_align_within_one_logical_px_on_full_and_compact(self) -> None:
        view = make_twin_view("live", now_s=10.0)
        geom = view.snapshot.geometry
        for compact, rect in (
            (False, QtCore.QRectF(0.0, 0.0, 460.0, 380.0)),
            (True, QtCore.QRectF(0.0, 0.0, 92.0, 76.0)),
        ):
            tr = build_cutaway_transform(geom, rect, compact=compact)
            self.assertTrue(tr.calibrated)
            for st in geom.stations:
                if st.enabled and st.center_z_cm is not None:
                    self.assertAlmostEqual(tr.station_y(st), tr.z_to_y(st.center_z_cm), delta=1.0)
            # Positive-up frame: LOAD (-5 cm) must draw strictly above SQUID (-30 cm).
            load_st = next(s for s in geom.stations if s.kind is StationKind.LOAD)
            squid_st = next(s for s in geom.stations if s.kind is StationKind.SQUID)
            self.assertLess(tr.station_y(load_st), tr.station_y(squid_st))

    def test_illustrative_diameters_and_overlapping_callouts_stagger(self) -> None:
        view = make_twin_view("live", now_s=10.0)
        mech_missing = replace(
            view.snapshot.geometry.mechanical,
            shield_radius_cm=None,
            dewar_radius_cm=None,
            tube_inner_radius_cm=None,
        )
        geom = replace(
            view.snapshot.geometry,
            mechanical=mech_missing,
            issues=(GeometryIssue.STATION_DIMENSIONS_UNKNOWN,),
        )
        snap = replace(view.snapshot, geometry=geom)
        presenter = TwinPresenter(InMemoryTwinReader(snap), now=FakeClock(10.0))
        page = InstrumentTwinPage(presenter)
        try:
            page.show()
            self.app.processEvents()
            self.assertIn("Heights to scale · diameters illustrative", page.subtitle_label.text())
            tr = page.cutaway.last_transform
            self.assertIsNotNone(tr)
            self.assertTrue(tr.calibrated)
            self.assertFalse(tr.diameters_calibrated)
        finally:
            self._cleanup(page)

        # Colliding station heights stagger by >= 16 px while anchors remain exact.
        placed = stagger_callouts(
            [
                (120.0, "AF Axial", StationKind.AF_AXIAL),
                (121.0, "IRM Pulse", StationKind.IRM),
                (122.0, "Suscept.", StationKind.SUSCEPTIBILITY),
            ],
            min_gap=16.0,
            y_min=20.0,
            y_max=300.0,
        )
        self.assertEqual([item[0] for item in placed], [120.0, 121.0, 122.0])
        for a, b in zip(placed, placed[1:]):
            self.assertGreaterEqual(b[1] - a[1], 16.0 - 1e-6)

    def test_palette_contrast_meets_wcag_thresholds_in_light_and_dark(self) -> None:
        for pal in (resolve_twin_palette(_light_palette()), resolve_twin_palette(_dark_palette())):
            canvas = pal.canvas_top
            surface = pal.surface
            # Primary text >= 4.5:1 on both canvas and surface.
            self.assertGreaterEqual(contrast_ratio(pal.ink, canvas), 4.5)
            self.assertGreaterEqual(contrast_ratio(pal.ink, surface), 4.5)
            self.assertGreaterEqual(contrast_ratio(pal.maroon, surface), 4.5)
            self.assertGreaterEqual(contrast_ratio(pal.warning_text, pal.warning_bg), 4.5)
            self.assertGreaterEqual(contrast_ratio(pal.fault_text, pal.fault_bg), 4.5)
            self.assertGreaterEqual(contrast_ratio(pal.sim_badge_text, pal.sim_badge_bg), 4.5)
            # Essential graphics / secondary ink >= 3:1.
            self.assertGreaterEqual(contrast_ratio(pal.muted, surface), 3.0)
            self.assertGreaterEqual(contrast_ratio(pal.teal, pal.pickup_cavity), 3.0)

    def test_responsive_reflow_accessibility_focus_order_and_escape(self) -> None:
        view = make_twin_view("live", now_s=10.0)
        presenter = TwinPresenter(InMemoryTwinReader(view.snapshot), now=FakeClock(10.0))
        card = TwinCompactCard(presenter)
        page = InstrumentTwinPage(presenter)
        try:
            card.show()
            card.resize(700, 120)
            self.app.processEvents()
            self.assertFalse(card.is_reflowed())
            card.resize(500, 160)
            self.app.processEvents()
            self.assertTrue(card.is_reflowed())

            # The shared bounds guard otherwise fits both sizes to Qt's 800px offscreen desktop.
            desktop = QtCore.QRect(0, 0, 1920, 1080)
            with patch("rapidpy_common.ui._screen_area_for_widget", return_value=desktop):
                page.show()
                page.resize(1080, 720)
                self.app.processEvents()
                self.assertEqual(page.width(), 1080)
                self.assertFalse(page.is_stacked_narrow())
                page.resize(720, 520)
                self.app.processEvents()
                self.assertEqual(page.width(), 720)
                self.assertTrue(page.is_stacked_narrow())

            # Required accessible names.
            self.assertEqual(card.accessibleName(), "Instrument twin summary")
            self.assertEqual(card.open_button.accessibleName(), "Open full instrument twin")
            self.assertEqual(
                page.cutaway.accessibleName(),
                "Cutaway showing specimen position and instrument stations",
            )
            self.assertEqual(page.lift_readout.accessibleName(), "Lift position in centimetres")
            self.assertEqual(page.turn_readout.accessibleName(), "Turning angle in degrees")
            self.assertEqual(page.changer_readout.accessibleName(), "Changer slot")
            self.assertEqual(page.af_axial_readout.accessibleName(), "AF axial field envelope")
            self.assertEqual(page.vacuum_readout.accessibleName(), "Vacuum output status")

            # Focus order chain: header controls -> alarm summary -> readouts/traces -> baseline actions.
            chain = page.focus_order_widgets()
            self.assertEqual(
                chain,
                (
                    page.reduced_motion_check,
                    page.close_button,
                    page.alarm_bar,
                    page.raw_toggle,
                    page.idle_watch_check,
                    page.baseline_button,
                ),
            )

            # Raw readbacks drawer toggles cleanly.
            self.assertFalse(page.raw_drawer.isVisible())
            page.raw_toggle.click()
            self.app.processEvents()
            self.assertTrue(page.raw_drawer.isVisible())
            self.assertIn("Epoch 1", page.raw_drawer.text())

            # Esc dismisses full page.
            QtTest.QTest.keyClick(page, QtCore.Qt.Key.Key_Escape)
            self.app.processEvents()
            self.assertFalse(page.isVisible())
        finally:
            self._cleanup(page, card)

    def test_reduced_motion_persistence_and_no_pulsing(self) -> None:
        # At now_s=9.80 (0.05 s into 0.125 s AF UP ramp), view.animating is True.
        view = make_twin_view("live", now_s=10.0)
        clock = FakeClock(9.80)
        with TemporaryDirectory() as tmp:
            ini = QtCore.QSettings(str(Path(tmp) / "prefs.ini"), QtCore.QSettings.Format.IniFormat)
            presenter = TwinPresenter(InMemoryTwinReader(view.snapshot), now=clock, settings=ini)
            card = TwinCompactCard(presenter)
            presenter.register_surface(card)
            try:
                card.show()
                self.app.processEvents()
                self.assertTrue(presenter.view.animating)
                self.assertEqual(presenter.timer_interval_ms, ANIMATING_INTERVAL_MS)

                presenter.set_reduced_motion(True)
                presenter.set_expanded(True)
                self.assertEqual(presenter.timer_interval_ms, IDLE_INTERVAL_MS)
                # Smoothstep overlay is instant under reduced motion.
                self.assertEqual(presenter.overlay_alpha("glow", True), 1.0)
                self.assertEqual(presenter.overlay_alpha("glow", False), 0.0)
            finally:
                self._cleanup(card)

            # Re-open settings and verify persistence under ui/instrument_twin/.
            ini.sync()
            presenter2 = TwinPresenter(None, now=clock, settings=ini)
            self.assertTrue(presenter2.reduced_motion)
            self.assertTrue(presenter2.expanded)

    def test_specimen_z_cm_is_read_directly_without_recomputing(self) -> None:
        base = make_twin_view("live", now_s=10.0)
        # Override specimen_z_cm explicitly to a distinct sentinel value (-12.34 cm).
        overridden = replace(base, specimen_z_cm=-12.34)
        presenter = TwinPresenter(None, now=FakeClock(10.0))
        presenter.set_fixture_view(overridden, now_s=10.0)
        card = TwinCompactCard(presenter)
        try:
            self.assertIn("-12.34 cm", card.lift_label.text())
        finally:
            self._cleanup(card)

    def test_chain_changer_inset_and_reference_unavailable(self) -> None:
        base = make_twin_view("live", now_s=10.0)
        chain_geom = ChangerGeometry(
            ChangerKind.CHAIN,
            load_slot=1,
            pitch_cm=None,
            slot_bounds=(1, 12),
        )
        snap = replace(
            base.snapshot,
            geometry=replace(
                base.snapshot.geometry,
                changer=chain_geom,
                issues=(GeometryIssue.CHAIN_PITCH_UNKNOWN,),
            ),
            changer=ChangerReading(
                Stamp(1, Source.CHANGER, "test", 1, 9.8, Provenance.LIVE, ValueKind.OBSERVED),
                requested_slot=2,
                observed_slot=12,
                reference_verified=True,
            ),
        )
        presenter = TwinPresenter(InMemoryTwinReader(snap), now=FakeClock(10.0))
        inset = ChangerInsetWidget(presenter)
        try:
            inset.show()
            self.app.processEvents()
            self.assertFalse(inset.grab().isNull())

            # Reference unavailable (no anchor slot).
            snap_no_ref = replace(
                snap,
                geometry=replace(snap.geometry, changer=ChangerGeometry(ChangerKind.CHAIN, load_slot=None, slot_bounds=None)),
                changer=None,
            )
            presenter._reader.set_snapshot(snap_no_ref)
            presenter.refresh(force=True)
            self.assertFalse(inset.grab().isNull())
        finally:
            self._cleanup(inset)

    def test_panel_twin_injection_source_cup_baseline_and_error_containment(self) -> None:
        view = make_twin_view("live", now_s=10.0)
        clock = FakeClock(10.0)
        reader = InMemoryTwinReader(view.snapshot)
        monitor = InstrumentMonitor()

        with TemporaryDirectory() as tmp:
            cfg = AppConfig()
            cfg.general.data_dir = tmp
            cfg.general.nocomm = True

            panel = InstrumentMonitorPanel(
                monitor,
                lambda: cfg,
                lambda: ("measuring", "AF 5 mT"),
                lambda: (47, "Specimen A"),
                twin_reader=reader,
                now=clock,
            )
            try:
                panel.show()
                self.app.processEvents()
                # Reparented SourceCup renders with active cup metadata.
                cup_widget = panel.source_cup_widget
                self.assertTrue(cup_widget.isVisible())
                self.assertEqual(cup_widget.accessibleDescription(), "Cup 47 · Specimen A · Measuring")
                self.assertFalse(cup_widget.grab().isNull())

                # Opening full page shares the exact same presenter and routes baseline controls.
                page = panel.open_twin_page()
                self.app.processEvents()
                self.assertIs(page._presenter, panel.presenter)
                self.assertEqual(panel.baseline_action(), "start_baseline")

                page.baseline_button.click()
                self.app.processEvents()
                self.assertEqual(panel.baseline_status()["state"], "recording")
                monitor.publish("idle", simulated=True, volts=(0.1, 0.2, 0.3), moment=(1e-6, 2e-6, 3e-6))

                # Inject a paint exception: twin enters Twin unavailable for epoch 1,
                # while baseline controls remain accessible and functional.
                panel.twin_card.thumbnail._injected_paint_error = RuntimeError("simulated paint fault")
                panel.twin_card.thumbnail.grab()
                self.app.processEvents()
                self.assertTrue(panel.presenter.unavailable)
                self.assertFalse(panel.presenter.timer_active)
                self.assertIn("Twin unavailable", panel.twin_card.headline_label.text())

                # Baseline stop still succeeds cleanly while twin is unavailable!
                self.assertTrue(panel.set_baseline_recording(False))
                panel._log.thread.join(3)
                panel.refresh()
                self.assertEqual(panel.baseline_status()["state"], "saved")
                self.assertGreaterEqual(panel.baseline_status()["samples"], 1)

                # Epoch reset clears Twin unavailable cleanly.
                panel.twin_card.thumbnail._injected_paint_error = None
                reader.set_snapshot(replace(view.snapshot, epoch=2, revision=2))
                panel.presenter.refresh(force=True)
                self.assertFalse(panel.presenter.unavailable)
                self.assertNotIn("Twin unavailable", panel.twin_card.headline_label.text())
            finally:
                panel.stop_recording()
                panel.close_twin_page()
                self._cleanup(panel)


if __name__ == "__main__":
    unittest.main()
