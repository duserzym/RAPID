"""Offscreen drive-limit checks using only fake ADwin controllers."""

import ctypes
import json
import os
from pathlib import Path
import sys
import time
import unittest
from unittest.mock import Mock, patch

if sys.platform == "win32":
    ctypes.windll.kernel32.SetErrorMode(0x8003)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtTest import QTest

from adwin_comms import app as comms
from tests.test_aux_adwin_safety import DiagnosticFixture
from rapidpy_common.relay_wiring import RelayWiring


class DriveLimitTests(DiagnosticFixture, unittest.TestCase):
    def setUp(self):
        super().setUp()
        self.ctrl.board.wiring = RelayWiring().confirmed_in_tester()
        self.app = comms.QtWidgets.QApplication.instance() or comms.QtWidgets.QApplication([])
        original_font = self.app.font()
        font_path = Path("C:/Windows/Fonts/segoeui.ttf")
        if font_path.exists():
            font_id = comms.QtGui.QFontDatabase.addApplicationFont(str(font_path))
            self.addCleanup(comms.QtGui.QFontDatabase.removeApplicationFont, font_id)
        self.app.setFont(comms.QtGui.QFont("Segoe UI", 10))
        self.addCleanup(self.app.setFont, original_font)
        self.config_path = Path(self.directory.name) / "comms.json"
        for patcher in (
            patch.object(comms, "CONFIG_PATH", self.config_path),
            patch.object(comms.AdwinCommsApp, "_try_init_dll", autospec=True),
            patch.object(comms, "append_tester_log"),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def make_window(self):
        window = comms.AdwinCommsApp()
        window._ctrl = self.ctrl
        window._booted = True
        window._update_hw_enabled()
        self.addCleanup(window.deleteLater)
        return window

    def assert_ranges(self, window, sine, dac):
        self.assertEqual(window._spin_amp.maximum(), sine)
        self.assertEqual((window._spin_dac_v.minimum(), window._spin_dac_v.maximum()), (-dac, dac))

    def choose_full_range(self, window, *, accept):
        buttons = Mock(), Mock()
        dialog = Mock()
        dialog.addButton.side_effect = buttons
        dialog.clickedButton.return_value = buttons[0 if accept else 1]
        message_box = comms.QtWidgets.QMessageBox
        with patch.object(comms.QtWidgets, "QMessageBox", return_value=dialog) as factory:
            factory.Icon = message_box.Icon
            factory.ButtonRole = message_box.ButtonRole
            window._combo_drive_mode.setCurrentIndex(1)
        dialog.setDefaultButton.assert_called_once_with(buttons[1])
        dialog.setEscapeButton.assert_called_once_with(buttons[1])
        self.assertEqual([call.args[0] for call in dialog.addButton.call_args_list], ["Use full range", "Keep limit"])
        dialog.setText.assert_called_once_with(
            "Only use full range with the station cable unplugged and the DAC jumpered to the ADC. "
            "Confirm the amplifier is disconnected or switched off."
        )

    def wait_for_output(self, window):
        deadline = time.monotonic() + 3
        while window._output_worker is not None and time.monotonic() < deadline:
            QTest.qWait(5)
        self.assertIsNone(window._output_worker)

    def test_default_and_relaunch_are_limited_even_with_old_unlocked_config(self):
        self.config_path.write_text(json.dumps({"drive_mode": "loopback_only", "full_range": True}))
        window = self.make_window()
        self.assert_ranges(window, 1, 1)
        self.assertEqual(window._combo_drive_mode.currentText(), "Amplifier connected - limited to 1 V")
        self.assertEqual(window._lbl_drive_mode.property("status"), "ready")
        self.choose_full_range(window, accept=True)
        relaunched = self.make_window()
        self.assert_ranges(relaunched, 1, 1)
        self.assertEqual(relaunched._combo_drive_mode.currentIndex(), 0)

    def test_unlock_must_be_accepted_and_return_to_limited_needs_no_dialog(self):
        window = self.make_window()
        self.choose_full_range(window, accept=False)
        self.assert_ranges(window, 1, 1)
        self.assertEqual(window._combo_drive_mode.currentIndex(), 0)
        self.choose_full_range(window, accept=True)
        self.assert_ranges(window, 9.999, 10)
        self.assertEqual(window._lbl_drive_mode.property("status"), "warning")
        self.assertIn("Loopback only", window._lbl_drive_mode.text())
        with patch.object(comms.QtWidgets, "QMessageBox") as dialog:
            window._combo_drive_mode.setCurrentIndex(0)
            dialog.assert_not_called()
        self.assert_ranges(window, 1, 1)
        self.assertIn("Drive limit mode: Amplifier connected", window._console.toPlainText())
        self.assertTrue(any("Drive limit mode: Loopback only" in call.args[0]
                            for call in comms.append_tester_log.call_args_list))

    def test_cap_is_persisted_and_updates_ranges_immediately(self):
        window = self.make_window()
        cap = window._spin_drive_limit
        self.assertEqual((cap.minimum(), cap.maximum()), (0.05, 9.999))
        cap.setValue(0.25)
        self.assert_ranges(window, 0.25, 0.25)
        self.assertIn("cap changed from 1 V to 0.25 V", window._console.toPlainText())
        saved = json.loads(self.config_path.read_text())
        self.assertEqual(saved["amp_connected_max_v"], 0.25)
        self.assertNotIn("drive_mode", saved)
        self.assert_ranges(self.make_window(), 0.25, 0.25)

    def test_invalid_config_values_fall_back(self):
        for value in (0, -1, float("nan"), 10, 0.049, "invalid", None, True):
            with self.subTest(value=value):
                self.config_path.write_text(json.dumps({"amp_connected_max_v": value}))
                self.assertEqual(comms._load_config().amp_connected_max_v, 1.0)

    def test_over_limit_requests_do_not_write_or_begin_recovery(self):
        window = self.make_window()
        for spin, run, volts in ((window._spin_dac_v, window._write_dac, -2.0),
                                 (window._spin_amp, window._run_sig, 2.0)):
            with self.subTest(volts=volts):
                spin.setValue(volts)
                run()
                self.assertIn(f"{volts:+g} V refused", window.statusBar().currentMessage())
                self.assertIn(f"{volts:+g} V refused", window._console.toPlainText())
        self.assertEqual(self.ctrl.mock_calls, [])

    def test_typed_over_limit_request_is_still_refused_after_edit_finishes(self):
        window = self.make_window()
        spin = window._spin_dac_v
        spin.lineEdit().selectAll()
        QTest.keyClicks(spin.lineEdit(), "2.5")
        QTest.keyClick(spin.lineEdit(), comms.QtCore.Qt.Key.Key_Return)
        window._write_dac()
        self.assertIn("+2.5 V refused", window.statusBar().currentMessage())
        self.assertEqual(self.ctrl.mock_calls, [])
        spin.lineEdit().selectAll()
        QTest.keyClicks(spin.lineEdit(), "0.5")
        window._write_dac()
        self.wait_for_output(window)
        self.ctrl.set_dac.assert_called_once_with(1, 0.5)
        window._manual_diagnostic.close()

    def test_output_paths_reject_bypassed_widgets(self):
        window = self.make_window()
        action = Mock()
        with patch.object(window, "_start_output_worker") as start:
            window._manual_write({"action": "dac_output", "channel": 1, "voltage": -1.1}, action, "test")
            with self.assertRaisesRegex(comms.AdwinError, "Drive limit"):
                start.call_args.args[0]()
        action.assert_not_called()

        failures = []
        worker = comms.SineLoopbackWorker(self.ctrl, 5, 1.1, 1, 1000, 1, 1)
        worker.failed.connect(failures.append)
        worker.run()
        self.assertIn("Drive limit", failures[0])
        self.assertEqual(self.ctrl.mock_calls, [])
        self.assertIsNone(self.store.pending())

    def test_self_test_uses_both_capped_polarities_and_records_plan(self):
        self.ctrl.set_af_relays.side_effect = {"axial": 3, "transverse": 5, "off": 0}.__getitem__
        voltage = 0.0

        def set_voltage(_, value):
            nonlocal voltage
            voltage = value

        self.ctrl.set_dac.side_effect = set_voltage
        self.ctrl.get_adc.side_effect = lambda _: voltage
        self.ctrl.get_digout.side_effect = lambda: self.ctrl.set_digout.call_args.args[0] if self.ctrl.set_digout.called else 0
        self.ctrl.get_par.return_value = 0xDEAD
        self.ctrl.get_fpar.return_value = 3.14159
        results, failures, done = [], [], []
        worker = comms.SelfTestWorker(self.ctrl, 1, 1, drive_limit_v=0.05)
        worker.step_done.connect(lambda message, passed: results.append(message))
        worker.failed.connect(failures.append)
        worker.all_done.connect(lambda passed, total: done.append((passed, total)))
        with patch.object(comms.time, "sleep"):
            worker.run()
        self.assertEqual(failures, [])
        self.assertEqual(done, [(8, 8)])
        self.assertEqual([call.args[1] for call in self.ctrl.set_dac.call_args_list], [0.05, 0, -0.05, 0, 0])
        self.assertEqual(sum("scaled from ±5 V by drive limit" in message for message in results), 2)
        plan = self.store.read()["record"]["operation"]
        self.assertEqual((plan["drive_limit_v"], plan["drive_mode"]), (0.05, "amplifier_connected"))

    def test_sine_and_manual_dac_record_active_limit_and_mode(self):
        worker = comms.SineLoopbackWorker(self.ctrl, 5, 2, 1, 1000, 1, 1,
                                         drive_limit_v=9.999, drive_mode=comms.FULL_RANGE_MODE)
        self.ctrl.run_dense_loopback.side_effect = RuntimeError("fake capture")
        worker.run()
        plan = self.store.read()["record"]["operation"]
        self.assertEqual((plan["drive_limit_v"], plan["drive_mode"]), (9.999, "loopback_only"))

        window = self.make_window()
        window._spin_dac_v.setValue(0.5)
        window._write_dac()
        self.wait_for_output(window)
        plan = self.store.pending()["plan"]["initial_request"]
        self.assertEqual((plan["drive_limit_v"], plan["drive_mode"]), (1, "amplifier_connected"))
        window._manual_diagnostic.close()

    def test_return_to_limited_verifies_held_dac_above_cap_off(self):
        window = self.make_window()
        self.choose_full_range(window, accept=True)
        window._spin_dac_v.setValue(2)
        window._write_dac()
        self.wait_for_output(window)
        self.ctrl.set_dac.assert_called_once_with(1, 2)
        window._combo_drive_mode.setCurrentIndex(0)
        self.wait_for_output(window)
        self.assert_ranges(window, 1, 1)
        self.assertFalse(window._outputs_owned())
        self.assertEqual(self.ctrl.recover_safe_field.call_count, 2)
        window._write_dac()
        self.ctrl.set_dac.assert_called_once_with(1, 2)
