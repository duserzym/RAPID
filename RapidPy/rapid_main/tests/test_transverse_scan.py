"""Transverse scan sequencing, failure recovery, and operator controls."""
from contextlib import nullcontext
from dataclasses import replace
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
import unittest
from unittest.mock import Mock, patch

from PySide6 import QtCore, QtTest, QtWidgets

from rapid_main.config import AppConfig
from rapid_main.af_treatment import plan_calibrated_af_ramp
from rapid_main.autocal import (
    AfPoint, CalibrationService, Mode, MountConfirmation, RunState, StationSnapshot, Sweep,
)
from rapid_main.autocal.simulation import VirtualClock
from rapid_main.autocal.station import NativeStation
from rapid_main.diagnostic_services import AfDemagBackendAdapter, DCMotorBackendAdapter
from rapid_main.panels.transverse_scan import TransverseScanDialog
from rapid_main.transverse import plan_transverse_scan
from rapid_main.transverse_scan import NativeTransverseScan, SimulatedTransverseScan, TransverseScanPause
from rapidpy_common.adwin_af import AdwinBoardConfig, AdwinCoilLimits, AdwinRampResult
from rapidpy_common.af_readback_guard import AfReadbackGuard
from rapidpy_common.gaussmeter import GaussmeterReading
from rapidpy_common.hardware import HardwareError, MotorControllerConfig, MoveResult, convert_angle_to_pos
from rapidpy_common.hardware_safety import HardwareSafetyError, HardwareSafetyStore

from test_autocal_af import curve_request
from tests.af_fakes import configured_af, confirmed_relay_wiring


class NativeTransverseScanTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.store = HardwareSafetyStore(Path(directory.name) / "safety.json")
        self.config = AppConfig()
        self.config.af_demag = configured_af()
        self.config.motor_station.lift_counts_per_cm = 1000
        self.config.general.operator = "Test Operator"
        self.motors = DCMotorBackendAdapter(port="COM3", baud=9600)
        self.motors._station_baud = 9600
        self.motors._connected = True
        self.motors._safety_store = self.store
        client = self.motors._client = Mock(config=MotorControllerConfig(), is_connected=True)
        self.actual = 0.
        self.height = self.config.af_demag.coil_position
        self.events = []
        self.cancel = False
        self.stop_failure = False
        self.af_failure = False

        def read(axis, registers):
            if axis.name == "UpDown":
                return self.height, 0
            return convert_angle_to_pos(self.actual, client.config.turning_motor_full_rotation), int(self.stop_failure)

        def rotate(axis, angle):
            self.assertEqual(axis.name, "Turning")
            self.assertIsNotNone(self.store.pending())
            self.actual = angle
            self.events.append(("move", angle))
            position, _ = read(axis, None)
            return MoveResult(position, position, True)

        client.read_registers.side_effect = read
        client.turning_motor_rotate.side_effect = rotate
        controller = Mock(board=AdwinBoardConfig(), limits=AdwinCoilLimits())
        controller.last_safe_field_recovery = {
            "outputs_zero_confirmed": True, "safe_state_confirmed": True, "simulated": False,
        }
        with patch("rapid_main.diagnostic_services._verify_adwin_controller", return_value=1):
            self.af = AfDemagBackendAdapter(self.config.af_demag, controller=controller)

        def safe_field():
            self.events.append(("field_off", self.actual))
            if self.af_failure:
                raise RuntimeError("relay readback failure")

        def ramp(request, *, should_cancel, guard):
            self.assertIsNotNone(self.store.pending())
            self.assertEqual(request.active_coil, "transverse")
            self.assertFalse(should_cancel())
            self.events.append(("ramp", self.actual))
            return AdwinRampResult(100, 100, 20, 35, 1., 1.25, .1, .001, 10.)

        controller.recover_safe_field.side_effect = safe_field
        controller.run_ramp.side_effect = ramp
        self.meter = Mock()
        self.meter.reset_peak.side_effect = lambda: self.events.append(("reset", self.actual))
        readings = iter([0., -12., 0., 4., 0., 5.])
        self.meter.read.side_effect = lambda **_: GaussmeterReading(next(readings), 0., 1, "G", "G", 1, "DC Peak", 3, None)
        self.plan = plan_transverse_scan(0., 90., 45., 50., 14)
        self.station = NativeTransverseScan(self.config, self.motors, self.af,
                                            meter_factory=lambda **_: self.meter, wait=lambda *_: None)
        self.options = dict(cancelled=lambda: self.cancel, progress=lambda _: None)

    def confirm_wiring(self):
        self.enterContext(confirmed_relay_wiring())
        self.af._controller.board = AdwinBoardConfig.for_station()

    def test_autocal_mode_two_capture_and_separate_recovery_route(self):
        self.confirm_wiring()
        native = NativeStation(self.station, calibrated_capture_qualified=True)
        controller = self.af._controller
        expected = AdwinRampResult(100, 100, 20, 35, 1.25, 1.25, .1, .001, 10.)
        ramp = plan_calibrated_af_ramp("Verify AF curve", 125, "axial", self.config.af_demag)
        point = AfPoint(1, Sweep.VERIFY, ramp.ramp_peak_v, 125, ramp.monitor_peak_v, ramp)
        operation = {"action": "autocal_af_verify", "coil": "AXIAL", "field_limit_mT": 200,
                     "run_id": "fixture-run", "plan_sha256": "fixture-hash"}

        def fake_ramp(request, *, capture_monitor_peak, should_cancel, guard):
            self.assertEqual(request.ramp_mode, 2)
            self.assertTrue(capture_monitor_peak)
            self.assertFalse(should_cancel())
            self.assertIsInstance(guard, AfReadbackGuard)
            self.af_failure = True
            return expected

        controller.run_ramp.side_effect = fake_ramp
        previous_halt = lambda: True
        self.af.set_halt_check(previous_halt)

        def acquire(session):
            self.assertEqual(session.stationary_pose(), (self.height, 0))
            self.assertIs(session.ramp(point, cancelled=lambda: False), expected)
            self.assertIs(self.af._halt_check, previous_halt)

        with self.assertRaises(HardwareSafetyError):
            native.run(operation, acquire, before_finish=lambda _: None)
        self.assertFalse(self.station.pending_recovery())
        self.assertEqual(native.pending()["plan"]["action"], "autocal_af_verify")
        with self.assertRaises(HardwareSafetyError):
            self.station.recover(**self.options)
        self.af_failure = False
        self.config.af_demag.axial_hardware_field_cap_mT = 190
        self.events.clear()
        self.motors._client.read_registers.reset_mock()
        verified = Mock()
        with self.assertRaisesRegex(HardwareSafetyError, "Restore the hardware field cap"):
            native.recover(before_finish=verified)
        self.assertEqual(self.events, [("field_off", self.actual)])
        self.motors._client.read_registers.assert_called()
        verified.assert_not_called()
        self.assertIsNotNone(native.pending())
        self.config.af_demag.axial_hardware_field_cap_mT = 200
        native.recover(before_finish=lambda record: self.assertTrue(record.safe_state_confirmed))
        self.assertIsNone(native.pending())
        self.assertEqual(controller.run_ramp.call_count, 1)

    def test_autocal_measurement_error_is_recorded_with_successful_native_cleanup(self):
        self.confirm_wiring()
        native = NativeStation(self.station)
        meter = Mock()
        meter.connect.side_effect = RuntimeError("fixture meter connection failure")
        service = CalibrationService(
            lambda: StationSnapshot(self.config, Mode.LIVE, self.config.general.operator),
            station_factory=lambda _: native, meter_factory=lambda *_: meter,
            lease=lambda *_: nullcontext(), pending=native.pending, clock=VirtualClock(),
            config_path=self.store.path.with_name("config.json"),
        )
        plan = service.preview(curve_request())
        mount = MountConfirmation(service.mount_challenge(plan), plan.operator, plan.plan_sha256,
                                  "", "fixture", True, True, True)
        report = service.run(plan, mount, cancel=Event(), emit=lambda _: None)
        self.assertEqual(report.state, RunState.FAILED, report.error)
        self.assertTrue(report.safe_state_confirmed)
        self.assertEqual(report.error, "fixture meter connection failure")
        self.assertIsNone(native.pending())
        self.assertIn(report.error, self.store.read()["record"]["error"])
        self.af._controller.run_ramp.assert_not_called()

    def test_field_calibration_uses_both_coils_without_rotating_the_probe(self):
        self.confirm_wiring()
        for coil in ("axial", "transverse"):
            with self.subTest(coil=coil):
                readings = iter([0., -12., 0., -20., 0., -39.])
                self.meter.read.side_effect = lambda **_: GaussmeterReading(
                    next(readings), 0., 1, "G", "G", 1, "DC Peak", 3, None)

                def ramp(request, *, should_cancel, capture_monitor_peak, guard):
                    self.assertTrue(capture_monitor_peak)
                    self.assertIsNotNone(self.store.pending())
                    self.assertEqual(request.active_coil, coil)
                    self.assertEqual(request.ramp_mode, 3)
                    self.assertFalse(should_cancel())
                    voltage = request.ramp_peak_voltage
                    self.events.append(("ramp", voltage))
                    return AdwinRampResult(100, 100, 20, 35, voltage * 2, voltage, .1, .001, 10.)

                self.af._controller.run_ramp.side_effect = ramp
                result = self.station.calibrate(coil, .1, .3, 3, 14, **self.options)
                self.assertEqual(result.coil, coil)
                self.assertFalse(result.simulated)
                self.assertAlmostEqual(result.points[-1][2], 3.9)
                self.assertFalse(any(event[0] == "move" for event in self.events))
                record = json.loads(Path(result.evidence_path).read_text())
                self.assertTrue(record["safe_state_confirmed"])
                self.assertEqual(record["operation"]["coil"], coil)
                self.events.clear()

    def test_field_calibration_refuses_to_start_without_commissioning_acknowledgement(self):
        self.confirm_wiring()
        self.config.af_demag.axial_drive_calibration = []
        with self.assertRaisesRegex(ValueError, "Readback guard in commissioning mode.*axial"):
            self.station.calibrate("axial", .1, .3, 3, 14, **self.options)
        self.assertFalse(self.events)
        self.meter.connect.assert_not_called()

    def test_calibration_refuses_excess_drive_and_nonincreasing_field(self):
        self.confirm_wiring()
        with self.assertRaisesRegex(ValueError, "limit"):
            self.station.calibrate("transverse", .1, 10., 3, 14, **self.options)
        self.assertIsNone(self.store.pending())
        self.assertFalse(self.events)
        readings = iter([0., 20., 0., 17.])
        self.meter.read.side_effect = lambda **_: GaussmeterReading(
            next(readings), 0., 1, "G", "G", 1, "DC Peak", 3, None)
        self.af._controller.run_ramp.side_effect = lambda request, **_: AdwinRampResult(
            100, 100, 20, 35, request.ramp_peak_voltage * 2, request.ramp_peak_voltage, .1, .001, 10.)
        with self.assertRaisesRegex(HardwareError, "increase cleanly"):
            self.station.calibrate("axial", .1, .3, 3, 14, **self.options)
        self.assertIsNone(self.store.pending())
        self.assertEqual(self.events[-1][0], "field_off")

    def test_signed_peak_and_separate_bounded_apply(self):
        self.confirm_wiring()
        result = self.station.scan(self.plan, **self.options)
        self.assertEqual(self.actual, 90.)
        self.assertAlmostEqual(result.best.peak_mT, -1.2)
        record = json.loads(Path(result.evidence_path).read_text())
        self.assertTrue(record["safe_state_confirmed"])
        self.assertEqual(record["operation"]["ramp"]["coil"], "transverse")
        ramp_events = [i for i, event in enumerate(self.events) if event[0] == "ramp"]
        self.assertEqual(len(ramp_events), 3)
        for index in ramp_events:
            self.assertEqual(self.events[index - 1][0], "reset")
            self.assertEqual(self.events[index + 1][0], "field_off")
        with self.assertRaisesRegex(HardwareSafetyError, "matches"):
            self.station.apply(replace(result, best=result.samples[1]), **self.options)
        self.assertEqual(self.station.apply(result, **self.options), 0.)
        self.assertEqual([event for event in self.events if event[0] == "ramp"],
                         [("ramp", 0.), ("ramp", 45.), ("ramp", 90.)])

    def test_rejects_wrong_lift_height_and_unbounded_start_before_motion(self):
        self.confirm_wiring()
        self.height -= 1001
        with self.assertRaisesRegex(HardwareError, "AF height"):
            self.station.scan(self.plan, **self.options)
        self.height += 1001
        self.actual = 360.
        with self.assertRaisesRegex(HardwareError, "encoder interval"):
            self.station.scan(self.plan, **self.options)
        self.motors._client.turning_motor_rotate.assert_not_called()
        self.meter.connect.assert_not_called()
        self.assertIsNone(self.store.pending())

    def test_cancelled_acquisition_checks_safe_state_without_next_ramp(self):
        self.confirm_wiring()
        self.station.wait = lambda seconds, _: setattr(self, "cancel", seconds == .5)
        with self.assertRaisesRegex(HardwareError, "stopped"):
            self.station.scan(self.plan, **self.options)
        self.af._controller.run_ramp.assert_called_once()
        self.assertTrue(self.store.read()["record"]["safe_state_confirmed"])
        self.meter.disconnect.assert_called_once()

    def test_pause_flushes_completed_reading_and_holds_station_until_resume(self):
        self.confirm_wiring()
        pause = TransverseScanPause()
        checkpoints = []

        def sampled(sample, checkpoint):
            checkpoints.append(checkpoint)
            if len(checkpoints) == 1:
                pause.request()

        def progress(message):
            if not message.startswith("Paused"):
                return
            with self.assertRaises(HardwareSafetyError):
                with HardwareSafetyStore(self.store.path).operation_lease():
                    self.fail("The paused station released its operation lease.")
            header, point = [json.loads(line) for line in Path(checkpoints[0]).read_text().splitlines()]
            self.assertEqual(header["operation_token"], self.store.pending()["token"])
            self.assertAlmostEqual(point["peak_mT"], -1.2)
            self.assertTrue(point["af_outputs_off"]["safe_state_confirmed"])
            self.assertEqual(self.motors._client.turning_motor_rotate.call_count, 1)
            self.af._controller.run_ramp.assert_called_once()
            pause.resume()

        result = self.station.scan(self.plan, **{**self.options, "progress": progress}, pause=pause, sampled=sampled)
        self.assertEqual(len(checkpoints), len(result.samples))
        self.assertEqual(len(Path(checkpoints[0]).read_text().splitlines()), len(result.samples) + 1)
        self.assertIn({"readings_checkpoint": checkpoints[0]}, self.store.read()["record"]["observations"])

    def test_pose_change_while_paused_preserves_partial_and_skips_next_ramp(self):
        self.confirm_wiring()
        pause = TransverseScanPause()

        def progress(message):
            if message.startswith("Paused"):
                self.height += 1
                pause.resume()

        with self.assertRaisesRegex(HardwareError, "Lift position changed at the pause boundary"):
            self.station.scan(self.plan, **{**self.options, "progress": progress}, pause=pause,
                              sampled=lambda *_: pause.request())
        self.af._controller.run_ramp.assert_called_once()
        self.assertIsNone(self.store.pending())
        observations = self.store.read()["record"]["observations"]
        checkpoint = next(record["readings_checkpoint"] for record in observations if "readings_checkpoint" in record)
        self.assertEqual(len(Path(checkpoint).read_text().splitlines()), 2)

    def test_recovery_preserves_checkpoint_when_shutdown_requires_retry(self):
        self.confirm_wiring()
        paths = []

        def sampled(_point, checkpoint):
            paths.append(Path(checkpoint))
            self.af_failure = self.cancel = True

        with self.assertRaisesRegex(HardwareSafetyError, "recovery required"):
            self.station.scan(self.plan, **self.options, sampled=sampled)
        self.assertIsNotNone(self.store.pending())
        self.assertEqual(len(paths), 1)
        original = paths[0].read_bytes()
        self.assertEqual(len(original.splitlines()), 2)
        self.af_failure = self.cancel = False
        self.station.recover(**self.options)
        self.assertIsNone(self.store.pending())
        self.assertEqual(paths[0].read_bytes(), original)
        self.assertIn({"readings_checkpoint": str(paths[0])}, self.store.read()["record"]["observations"])
        self.af._controller.run_ramp.assert_called_once()

    def test_recovery_requires_both_channels_and_never_replays_motion(self):
        self.confirm_wiring()
        self.af_failure = self.stop_failure = True
        with self.assertRaisesRegex(HardwareSafetyError, "recovery required"):
            self.station.scan(self.plan, **self.options)
        self.assertIsNotNone(self.store.pending())
        self.af_failure = False
        with self.assertRaisesRegex(HardwareSafetyError, "Motor stop"):
            self.station.recover(**self.options)
        self.assertIsNotNone(self.store.pending())
        self.stop_failure = False
        self.station.recover(**self.options)
        self.assertIsNone(self.store.pending())
        self.motors._client.turning_motor_rotate.assert_not_called()
        self.af._controller.run_ramp.assert_not_called()

    def test_recovery_reopens_disconnected_motor_ports_for_stop_only(self):
        self.motors._axes["Turning"].port = "COM5"
        self.motors._axes["Up/Down"].port = "COM6"
        self.motors._station_baud = 57600
        client = self.motors._client
        self.motors._connected = False
        client._connections = {}
        client.connect_for_stop.return_value = ({"COM5", "COM6"}, [])
        self.store.begin("station_diagnostic", {"action": "transverse_probe_scan"}, self.station._profile())
        self.assertEqual(self.store.pending()["profile"]["resources"]["motors"]["baud"], 57600)
        self.motors._station_baud = 115200
        with self.assertRaisesRegex(HardwareSafetyError, "profile"):
            self.station.recover(**self.options)
        client.connect_for_stop.assert_not_called()
        self.motors._station_baud = 57600
        self.station.recover(**self.options)
        client.connect.assert_not_called()
        client.connect_for_stop.assert_called_once()
        client.turning_motor_rotate.assert_not_called()
        client.disconnect.assert_called_once()
        self.assertIsNone(self.store.pending())

    def test_range_change_stops_the_scan_and_retains_signed_reading(self):
        self.confirm_wiring()
        self.meter.read.side_effect = [
            GaussmeterReading(0., 0., 1, "G", "G", 1, "DC Peak", 3, None),
            GaussmeterReading(-2., -2., 1, "G", "G", 1, "DC Peak", 2, None),
        ]
        with self.assertRaisesRegex(HardwareError, "range or units changed"):
            self.station.scan(self.plan, **self.options)
        observations = self.store.read()["record"]["observations"]
        self.assertEqual(next(item["dc_peak"]["peak_mT"] for item in observations if "dc_peak" in item), -.2)
        self.assertIsNone(self.store.pending())


class TransverseDialogTests(unittest.TestCase):
    def test_simulated_scan_reports_signed_peak_and_applies_separately(self):
        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        dialog = TransverseScanDialog(None, SimulatedTransverseScan(), lambda **_: None, simulated=True)
        self.addCleanup(dialog.close)
        self.assertFalse(dialog.apply_button.isEnabled())
        dialog.start_button.click()
        for _ in range(100):
            if not dialog.active:
                break
            QtTest.QTest.qWait(20)
        self.assertTrue(dialog.apply_button.isEnabled(), dialog.message.text())
        self.assertGreater(dialog.table.rowCount(), 2)
        self.assertIn("Simulated peak", dialog.message.text())
        dialog.apply_button.click()
        for _ in range(30):
            if not dialog.active:
                break
            QtCore.QCoreApplication.processEvents()
            QtTest.QTest.qWait(10)
        self.assertIn("Simulated angle", dialog.message.text())
        self.assertFalse(dialog.apply_button.isEnabled())
        app.processEvents()

    def test_stop_while_paused_preserves_table_and_disables_apply(self):
        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        dialog = TransverseScanDialog(None, SimulatedTransverseScan(), lambda **_: None, simulated=True)
        self.addCleanup(dialog.close)
        dialog.start_button.click()
        for _ in range(100):
            if dialog.table.rowCount() > 0:
                break
            QtTest.QTest.qWait(5)
        self.assertTrue(dialog.pause_button.isEnabled())
        dialog.pause_button.click()
        for _ in range(100):
            if dialog.message.text().startswith("Paused"):
                break
            QtTest.QTest.qWait(10)
        self.assertEqual(dialog.message.text(), "Paused between readings.")
        self.assertEqual(dialog.pause_button.text(), "Resume")
        count = dialog.table.rowCount()
        self.assertGreater(count, 0)
        dialog.stop_button.click()
        for _ in range(100):
            if not dialog.active:
                break
            QtTest.QTest.qWait(10)
        self.assertFalse(dialog.active)
        self.assertEqual(dialog.table.rowCount(), count)
        self.assertFalse(dialog.apply_button.isEnabled())
        app.processEvents()
