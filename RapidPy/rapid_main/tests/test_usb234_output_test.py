"""The bench dialog must leave physical outputs alone until the operator acts."""
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, call, patch
from uuid import uuid4

from PySide6 import QtWidgets

from rapid_main.app import MainWindow
from rapidpy_common.mcc_daq import MccError
from usb234_output_test.app import (
    AUXPORT, BIP10VOLTS, Usb234OutputTestDialog, _bench_dialog_lock, _registered_device,
)


class Usb234OutputTestDialogTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def setUp(self):
        self.daq = Mock()
        self.daq.analog_output.return_value = 32768
        self.dialog = Usb234OutputTestDialog("28BCBAA", self.daq)

    def _all_off_calls(self):
        return [
            call.analog_output(0, 0.0, BIP10VOLTS),
            call.analog_output(1, 0.0, BIP10VOLTS),
            *(call.release_digital_output(AUXPORT, bit) for bit in range(8)),
        ]

    def _arm_bench(self):
        self.dialog._armed.setChecked(True)
        self.assertEqual(self.daq.mock_calls, self._all_off_calls())
        self.daq.reset_mock()

    def test_guide_and_icon_are_available_without_arming(self):
        self.assertFalse(self.dialog.windowIcon().isNull())
        guide = next(button for button in self.dialog.findChildren(QtWidgets.QPushButton)
                     if button.text() == "Test Guide")
        guide_text = []

        def capture(dialog):
            guide_text.append(dialog.findChild(QtWidgets.QTextBrowser).toPlainText())

        with patch.object(QtWidgets.QDialog, "exec", new=capture):
            guide.click()
        self.assertIn("DIO0–DIO7", guide_text[0])
        self.assertIn("Rod vacuum valve (VacuumToggleA)", guide_text[0])
        self.assertIn("AOUT0 (pin 14, ARMVoltageOut)", guide_text[0])
        self.assertIn("DIO0 (pin 17, ARMSet)", guide_text[0])
        self.assertIn("ADwin generated the alternating", " ".join(guide_text[0].split()))
        self.assertEqual(self.daq.mock_calls, [])

    def test_opening_and_closing_disarmed_make_no_driver_calls(self):
        _, high = self.dialog._command_buttons[("digital", 2)]
        self.assertFalse(high.isEnabled())
        high.click()
        self.dialog.reject()
        self.assertEqual(self.daq.mock_calls, [])

    def test_can_switch_each_digital_line_low_high_and_off(self):
        self._arm_bench()
        self.assertEqual(len(self.dialog._command_buttons), 10)
        for bit in range(8):
            with self.subTest(bit=bit):
                output = ("digital", bit)
                low, high = self.dialog._command_buttons[output]
                off = self.dialog._off_buttons[output]
                adjacent = self.dialog._command_buttons[("digital", (bit + 1) % 8)][0]
                low.click()
                self.assertTrue(high.isEnabled())
                self.assertFalse(adjacent.isEnabled())
                high.click()
                self.assertEqual(self.daq.mock_calls, [
                    call.digital_output(AUXPORT, bit, False),
                    call.digital_output(AUXPORT, bit, True),
                ])
                self.assertTrue(off.isEnabled())
                off.click()
                self.assertEqual(self.daq.mock_calls[-1], call.release_digital_output(AUXPORT, bit))
                self.assertTrue(adjacent.isEnabled())
                self.daq.reset_mock()

    def test_custom_aout0_range_blocks_invalid_values_and_off_zeroes_output(self):
        self._arm_bench()
        for text in ("", "-0.001", "1.001", "0.7345", "invalid"):
            with self.subTest(text=text):
                self.dialog._aout0_voltage.setText(text)
                self.assertFalse(self.dialog._aout0_apply.isEnabled())
                self.dialog._apply_aout0()
                self.assertEqual(self.daq.mock_calls, [])
        for text in ("0.000", "0.734", "1.000"):
            with self.subTest(text=text):
                self.dialog._aout0_voltage.setText(text)
                self.assertTrue(self.dialog._aout0_apply.isEnabled())
                self.dialog._aout0_apply.click()
                self.dialog._off_buttons[("analog", 0)].click()
                self.assertEqual(self.daq.mock_calls, [
                    call.analog_output(0, float(text), BIP10VOLTS),
                    call.analog_output(0, 0.0, BIP10VOLTS),
                ])
                self.daq.reset_mock()

    def test_close_resets_all_outputs_after_using_aout1(self):
        self._arm_bench()
        _, one_volt = self.dialog._command_buttons[("analog", 1)]
        one_volt.click()
        self.dialog.reject()
        self.assertEqual(self.daq.mock_calls, [call.analog_output(1, 1.0, BIP10VOLTS), *self._all_off_calls()])

    def test_startup_reset_attempts_all_lines_and_blocks_test_on_error(self):
        self.daq.analog_output.side_effect = [RuntimeError("AOUT0 offline"), 32768]
        self._arm_bench()
        self.assertIn("AOUT0", self.dialog._status.text())
        self.assertFalse(self.dialog._command_buttons[("digital", 2)][1].isEnabled())
        self.daq.analog_output.side_effect = None
        self.dialog._reset_button.click()
        self.assertEqual(self.daq.mock_calls, self._all_off_calls())
        self.assertTrue(self.dialog._command_buttons[("digital", 2)][1].isEnabled())

    def test_failed_reset_blocks_further_commands_until_cleanup(self):
        self._arm_bench()
        self.daq.digital_output.side_effect = RuntimeError("write failed")
        self.daq.release_digital_output.side_effect = RuntimeError("reset failed")
        self.dialog.show()
        _, high = self.dialog._command_buttons[("digital", 2)]
        high.click()
        self.assertIn("reset failed", self.dialog._status.text())
        self.assertFalse(high.isEnabled())
        self.assertTrue(self.dialog._reset_button.isEnabled())
        self.dialog.close()
        self.assertTrue(self.dialog.isVisible())
        self.daq.release_digital_output.side_effect = None
        self.dialog._reset_button.click()
        self.assertTrue(high.isEnabled())
        self.dialog.reject()


class Usb234LaunchTests(unittest.TestCase):
    def test_built_in_test_reserves_station_resources_until_dialog_closes(self):
        window = Mock(
            config=SimpleNamespace(general=SimpleNamespace(nocomm=False)),
        )
        window._has_active_automation.return_value = False
        lease = window.acquire_devices.return_value
        with patch("usb234_output_test.app.show_output_test") as show:
            show.side_effect = lambda parent: lease.release.assert_not_called()
            MainWindow._launch_usb234_test(window)

        window.acquire_devices.assert_called_once_with(
            ("measurement", "vacuum", "af_demag", "irm"),
            "usb234_output_test",
            allow_reentrant=False,
        )
        show.assert_called_once_with(window)
        lease.release.assert_called_once_with()

    def test_built_in_test_cannot_open_during_automation_or_simulation(self):
        for nocomm, active in ((True, False), (False, True)):
            with self.subTest(nocomm=nocomm, active=active):
                window = Mock(config=SimpleNamespace(general=SimpleNamespace(nocomm=nocomm)))
                window._has_active_automation.return_value = active
                with patch("usb234_output_test.app.show_output_test") as show:
                    MainWindow._launch_usb234_test(window)
                show.assert_not_called()
                window.acquire_devices.assert_not_called()

    def test_lock_excludes_another_test_and_is_released_on_close(self):
        serial = uuid4().hex
        with _bench_dialog_lock(serial):
            with self.assertRaisesRegex(MccError, "Close the other RAPID bench test"):
                with _bench_dialog_lock(serial):
                    self.fail("A second dialog reserved the same board")
        with _bench_dialog_lock(serial):
            pass

    def test_existing_instacal_registration_is_preserved(self):
        ul = Mock()
        ul.get_board_number.return_value = 4
        with patch("usb234_output_test.app.MccDaq") as mcc:
            with _registered_device(ul, object(), 1026) as daq:
                self.assertIs(daq, mcc.return_value)
        mcc.assert_called_once_with(4)
        ul.create_daq_device.assert_not_called()
        ul.release_daq_device.assert_not_called()

    def test_temporary_registration_skips_occupied_number_and_is_released(self):
        class UlError(RuntimeError):
            errorcode = 1026

        ul = Mock(ULError=UlError)
        ul.get_board_number.return_value = -1
        ul.create_daq_device.side_effect = [UlError(), None]
        device = object()
        with patch("usb234_output_test.app.MccDaq") as mcc:
            with _registered_device(ul, device, 1026):
                ul.release_daq_device.assert_not_called()
        self.assertEqual(ul.create_daq_device.call_args_list, [call(99, device), call(98, device)])
        mcc.assert_called_once_with(98)
        ul.release_daq_device.assert_called_once_with(98)
