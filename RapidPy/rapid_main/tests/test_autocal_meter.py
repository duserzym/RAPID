from dataclasses import replace
from threading import Event
import unittest
from unittest.mock import Mock, patch

from rapid_main.autocal import CalibrationPreconditionError, MeterInfo, MeterRange, PeakMode, PeakSample
from rapid_main.autocal.meter import (
    BufferedPeak, DetectedUsbMeter, HirstPeakMeter, MeterQualification, QualifiedUsbPeakMeter,
    can_step_down, check_port, first_range, near_range, signed_mT,
)
from rapid_main.config import AppConfig
from rapidpy_common.adwin_af import AdwinAFController, AdwinBoardConfig, AdwinError, AdwinRampRequest
from rapidpy_common.gaussmeter import GaussmeterClient, GaussmeterReading, GaussmeterTimeoutError
from tests.af_fakes import confirmed_relay_wiring


class MeterTests(unittest.TestCase):
    def test_explicit_usb_selection_and_refusal(self):
        with patch("rapidpy_common.gaussmeter._Gm0GaussmeterBackend") as gm0, patch(
                "rapidpy_common.gaussmeter._FwBellGaussmeterBackend") as usb:
            usb.return_value.identity = "FW Bell,5180,ABC,1"
            factory = Mock(wraps=GaussmeterClient)
            meter = DetectedUsbMeter(factory)
            with self.assertRaisesRegex(CalibrationPreconditionError, "Qualified AF peak mode unavailable"):
                meter.connect(timeout_s=5.)
            factory.assert_called_once_with(backend="fwbell", mode=4)
            usb.return_value.connect.assert_called_once_with(timeout_s=5.)
            gm0.assert_not_called()
            meter.close()
            usb.return_value.disconnect.assert_called_once()

    def test_hirst_fixed_readback_waits_units_and_port_collisions(self):
        cfg = AppConfig()
        cfg.changer.port = "com017"
        with self.assertRaisesRegex(CalibrationPreconditionError, "COM17 is reserved"):
            check_port(cfg, 17)
        profile = MeterQualification(MeterInfo("gm0", "908A", "probe/COM9", "1", "profile",
                                               PeakMode.DC_PEAK, (MeterRange(2, 30, .001),), False),
                                     polarity=1, overload_upper_mT=12)
        client = Mock()
        clock = Mock(return_value=10)
        meter = HirstPeakMeter(client, profile, identify=lambda _: ("908A", "probe/COM9", "1"), clock=clock)
        meter.connect(timeout_s=8)
        client.connect.assert_called_once_with(timeout_s=5)
        client.raw_settings.return_value = (6, 1, 0)
        with self.assertRaises(CalibrationPreconditionError):
            meter.configure(2, PeakMode.DC_PEAK)
        for bad_mode in (0, 2, 3, 4):
            client.raw_settings.return_value = (2, bad_mode, 0)
            with self.assertRaises(CalibrationPreconditionError):
                meter.configure(2, PeakMode.DC_PEAK)
        client.raw_settings.return_value = (2, 1, 0)
        meter.configure(2, PeakMode.DC_PEAK)
        parent = Mock()
        parent.attach_mock(client.reset_peak, "reset")
        parent.attach_mock(client.null, "null")
        cancel = Event()
        meter.zero(wait=lambda duration, _: parent.wait(duration), cancel=cancel)
        self.assertEqual([(call[0], call.args) for call in parent.mock_calls],
                         [("wait", (1.,)), ("reset", ()), ("wait", (1.,)), ("null", ()), ("wait", (3.,))])
        reading = GaussmeterReading(12.5, .0125, 0, "mT", "T", 1, "DC Peak", 2, None)
        client.read.return_value = reading
        clock.side_effect = (8, 10)
        with self.assertRaises(GaussmeterTimeoutError):
            meter.read_fresh(timeout_s=2, after_monotonic_s=9)
        client.read.assert_not_called()
        sample = meter.read_fresh(timeout_s=2, after_monotonic_s=9)
        client.read.assert_called_once_with(wait_for_new_data=True, sample_timeout_s=2)
        self.assertTrue(sample.fresh)
        self.assertEqual((sample.signed_mT, sample.raw_value), (12.5, .0125))
        for value, unit in ((12.5, "mT"), (125, "G"), (.125, "kG")):
            self.assertEqual(signed_mT(value, unit), 12.5)
        with self.assertRaises(CalibrationPreconditionError):
            replace(profile, info=replace(profile.info, ranges=(MeterRange(0, 100, .01),))).validate()

    def test_qualified_usb_buffer_and_range_boundaries(self):
        profile = MeterQualification(MeterInfo("usb", "fixture", "serial", "1", "qual", PeakMode.AC_PEAK,
                                               (MeterRange(1, 100, .001),), True))
        transport = Mock()
        transport.discover.return_value = (("fixture", "serial", "1"),)
        transport.read_settings.return_value = (1, 4)
        fixture = PeakSample("", None, 1, PeakMode.AC_PEAK, .01, "mT", .01, .01, False, True, True)
        transport.baseline.return_value = fixture
        transport.read_buffer.return_value = BufferedPeak(
            tuple((i, replace(fixture, signed_mT=value)) for i, value in enumerate((0, -20, 0), 1)), 0, 3)
        meter = QualifiedUsbPeakMeter(transport, profile, clock=lambda: 0)
        meter.connect(timeout_s=5.)
        meter.configure(1, PeakMode.AC_PEAK)
        self.assertEqual(meter.read_fresh(timeout_s=2, after_monotonic_s=0).signed_mT, .01)
        meter.arm_peak()
        self.assertAlmostEqual(meter.read_fresh(timeout_s=2, after_monotonic_s=3).signed_mT, 20, delta=.2)
        meter.arm_peak()
        with self.assertRaisesRegex(CalibrationPreconditionError, "did not cover"):
            meter.read_fresh(timeout_s=2, after_monotonic_s=3.001)
        transport.read_settings.return_value = (1, 3)
        with self.assertRaises(CalibrationPreconditionError):
            meter.arm_peak()
        low = MeterRange(2, 30, .001)
        self.assertFalse(near_range(26.999, low))
        self.assertTrue(near_range(27, low))
        self.assertTrue(can_step_down(21, low))
        self.assertFalse(can_step_down(21.001, low))
        self.assertIsNone(first_range((low,), 27, None))


class MonitorCaptureTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(confirmed_relay_wiring())

    def test_capture_only_in_modes_two_and_three(self):
        controller = Mock(board=AdwinBoardConfig.for_station(), _coil_limits=lambda _: (10., 10.))
        controller._dll.ADB_Start.return_value = 0
        controller.get_par.side_effect = {4: 7, 5: 13, 6: 13, 7: 1, 8: 2}.__getitem__
        controller.get_fpar.return_value = 0.1
        controller.get_data_long.return_value = [1, -3, 1]
        controller.count_to_voltage.side_effect = lambda v: v / 10
        for mode in (0, 1, 2, 3, 4):
            with self.subTest(mode=mode):
                controller.reset_mock()
                request = AdwinRampRequest(1, 1, 1, 50, .2, "axial", ramp_mode=mode)
                if mode in {2, 3}:
                    result = AdwinAFController.run_ramp(controller, request, capture_monitor_peak=True)
                    self.assertEqual(result.monitor_peak_v, .3)
                    controller.get_data_long.assert_called_once_with(31, 1, 3)
                else:
                    with self.assertRaises(AdwinError):
                        AdwinAFController.run_ramp(controller, request, capture_monitor_peak=True)
                    controller.boot_board.assert_not_called()
        request.ramp_mode = 2
        controller.reset_mock()
        AdwinAFController.run_ramp(controller, request)
        controller.get_data_long.assert_not_called()
        controller.get_data_long.return_value = [1]
        with self.assertRaisesRegex(AdwinError, "incomplete"):
            AdwinAFController.run_ramp(controller, request, capture_monitor_peak=True)
