"""The instrument view mirrors reads and logs them without opening a port."""

import csv
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from PySide6 import QtWidgets

from rapid_main.instrument_monitor import InstrumentMonitor
from rapid_main.magnetometer import AxisObservation, SquidObservation
from rapid_main.offline_profile import offline_profile
from rapidpy_common.hardware import MotorAxisConfig


class InstrumentMonitorTests(unittest.TestCase):
    def test_source_cup_follows_the_compiled_command_across_workflow_phases(self):
        from rapid_main.app import MainWindow
        from rapid_main.queue_compiler import QueueCommand
        from rapidpy_common.sample_tray import tray_logical_position

        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        with TemporaryDirectory() as directory, offline_profile(Path(directory)):
            window = MainWindow()
            window._set_show_startup_guide(False)
            window.show()
            try:
                panel = window._instrument_panel
                tray = panel._diagram.source_cup
                window._queue_active = True
                window._queue_current_command = QueueCommand("Meas", 47, "site", "Specimen A")
                for phase in ("positioning", "measuring", "paused", "returning"):
                    window.set_flow_state(phase)
                    panel.refresh()
                    self.assertEqual(tray.accessibleDescription(), f"Cup 47 · Specimen A · {phase.capitalize()}")
                self.assertTrue(tray.isVisible())
                self.assertLess(tray._frame, 10)
                image = tray.grab().toImage()
                scale = image.devicePixelRatio()
                expected = (tray._centers[47] * scale).toPoint()
                empty = (tray._centers[46] * scale).toPoint()
                self.assertEqual(image.pixelColor(expected).name(), "#ffc56d")
                self.assertNotEqual(image.pixelColor(empty).name(), "#ffc56d")
                self.assertGreater(tray_logical_position(11)[0], tray_logical_position(1)[0])

                window._queue_current_command = QueueCommand("Meas", 12, "site", "Specimen B")
                window.set_flow_state("measuring")
                panel.refresh()
                self.assertEqual(tray.accessibleDescription(), "Cup 12 · Specimen B · Measuring")

                window._queue_current_command = QueueCommand("Holder", 46)
                panel.refresh()
                self.assertEqual(tray.accessibleDescription(), "No active queue cup")
                window._queue_current_command = QueueCommand("Meas", 12, "site", "Specimen B")
                window._queue_active = False
                panel.refresh()
                self.assertEqual(tray.accessibleDescription(), "No active queue cup")
            finally:
                window._queue_active = False
                window._shutdown_cleanup_requested = True
                window.close()
                window.deleteLater()
                app.processEvents()

    def test_cutaway_uses_station_levels_and_animates_practice_motion(self):
        from rapid_main.config import AppConfig
        from rapid_main.panels.instrument_monitor import InstrumentSchematic

        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        diagram = InstrumentSchematic()
        config = AppConfig()
        config.motion.sample_bottom = -5000
        config.motion.sample_top = -2000
        config.susceptibility.coil_position = -22700
        config.af_demag.coil_position = -42500
        config.motion.meas_pos = -97500
        config.motor_station.lift_floor_counts = -148955
        config.general.nocomm = False
        diagram.show_state("measuring", "NRM", {"UpDown": config.motion.measurement_position()}, config)
        levels = diagram._layout[3]
        self.assertEqual(diagram._height(-42500, levels), diagram._AF)
        self.assertEqual(diagram._height(config.motion.measurement_position(), levels), diagram._SQUID)
        self.assertIsNone(diagram._preview)
        self.assertIsNone(diagram._height(None, levels))

        config.general.nocomm = True
        with patch("rapid_main.panels.instrument_monitor.time.monotonic", side_effect=(1., 1.225, 1.8)):
            diagram.show_state("measuring", "NRM", {}, config)
            self.assertEqual(diagram._preview[0], diagram._TRAY)
            diagram.show_state("measuring", "NRM", {}, config)
            self.assertLess(diagram._TRAY, diagram._preview[0])
            self.assertLess(diagram._preview[0], diagram._SQUID)
            diagram.show_state("measuring", "NRM", {}, config)
            self.assertEqual(diagram._preview[0], diagram._SQUID)
            self.assertGreater(diagram._preview[1], 0)
        self.assertIn("Simulation", diagram.accessibleDescription())
        self.assertFalse(diagram.grab().isNull())
        diagram.deleteLater()
        app.processEvents()

    def test_records_axis_volts_and_calibrated_moment_without_replacing_existing_log(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "baseline.csv"
            monitor = InstrumentMonitor()
            recording = monitor.record(path)
            observation = SquidObservation("zero-before", 0, (
                AxisObservation("X", 2, .2, calibration=2.),
                AxisObservation("Y", -1, .4, calibration=-3.),
                AxisObservation("Z", 0, -.1, calibration=4.),
            ), completed_iso="2026-11-28T00:00:00+00:00")
            monitor.position(MotorAxisConfig("UpDown", 3, 3), 0., -235)
            monitor.observation(observation, .01)
            monitor.publish("measurement", simulated=False, moment=(1., 2., 3.))
            recording.stop()
            recording.thread.join(3)
            self.assertFalse(recording.thread.is_alive())
            self.assertFalse(recording.error)
            self.assertEqual(monitor.snapshot()[1], {"UpDown": -235})
            with path.open(newline="", encoding="utf-8") as stream:
                zero, measurement = tuple(csv.DictReader(stream))
            self.assertEqual(zero["source"], "zero-before")
            self.assertEqual(float(zero["x_dvm_v"]), .2)
            self.assertAlmostEqual(float(zero["x_emu"]), -.044)
            self.assertEqual(measurement["z_dvm_v"], "")
            before = path.read_bytes()
            duplicate = monitor.record(path)
            duplicate.stop()
            duplicate.thread.join(3)
            self.assertTrue(duplicate.error)
            self.assertEqual(path.read_bytes(), before)

    def test_main_window_readout_and_one_click_practice_logging(self):
        from rapid_main.app import MainWindow

        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        with TemporaryDirectory() as directory, offline_profile(Path(directory)):
            window = MainWindow()
            window._set_show_startup_guide(False)
            window.show()
            try:
                panel = window._instrument_panel
                panel._record.click()
                recording = panel._log
                window._observe_idle_squid()
                _, sample = window._instrument_monitor.snapshot()[0]
                self.assertTrue(sample.simulated)
                self.assertIsNotNone(sample.volts)
                self.assertIsNotNone(sample.moment_emu)
                window.set_flow_state("treating")
                panel.refresh()
                self.assertIn("Moment emu", panel._values.text())
                self.assertEqual(panel._diagram._layout[0], "treating")
                self.assertTrue(panel.isVisible())
                panel._record.click()
                recording.thread.join(3)
                self.assertFalse(recording.error)
                self.assertEqual(recording.count, 1)
                self.assertEqual(recording.path.parent.name, "SIMULATED")
            finally:
                window._shutdown_cleanup_requested = True
                window.close()
                window.deleteLater()
                app.processEvents()
