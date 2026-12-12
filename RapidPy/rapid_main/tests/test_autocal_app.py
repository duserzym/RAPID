"""Calibration admission and apply at the desktop composition boundary."""

from copy import deepcopy
from dataclasses import asdict
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from PySide6 import QtWidgets

from rapid_main.app import MainWindow
from rapid_main.autocal import CalibrationPreconditionError, Operation
from rapid_main.autocal.af import digest
from rapid_main.autocal.evidence import INTENT_SCHEMA, write_object
from rapid_main.config import AppConfig
from rapid_main.device_ownership import DeviceOwnershipError
from rapid_main.diagnostic_services import AfDemagBackendAdapter
from rapid_main.transverse_scan import HELPER
from rapid_main.offline_profile import offline_profile
from rapid_main.release_smoke import _check_instrument_monitor
from rapid_main.update_gate import busy_reason
from rapidpy_common.hardware import HardwareError

from tests.af_fakes import confirmed_relay_wiring
from test_autocal_af import configured, curve_request


class AutocalAppTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def setUp(self):
        folder = self.enterContext(TemporaryDirectory())
        self.config = self.enterContext(offline_profile(Path(folder)))

    def window(self):
        window = MainWindow()
        self.addCleanup(self.dispose, window)
        return window

    def dispose(self, window):
        window._shutdown_cleanup_requested = True
        window.close()
        window.deleteLater()
        self.app.processEvents()

    def test_menu_injects_service_and_worker_claim_blocks_app_admission(self):
        window = self.window()
        window._launch_af_field_calibration()
        panel = window._calibration_panel._autocal_panel
        self.assertIs(panel._service, window._autocal)
        self.assertEqual(window._stack.currentIndex(), 5)
        self.assertIsNot(window._autocal_snapshot.config, window.config)
        with window._autocal._claim(Operation.RUN):
            self.assertTrue(window._has_active_automation())
            self.assertFalse(window._queue_start_allowed())
            self.assertFalse(window._admit_prepared_queue(None))
            self.assertTrue(window._operating_mode_change_blocker(False))
            self.assertIsNotNone(busy_reason(window))
            with self.assertRaisesRegex(DeviceOwnershipError, "calibration"):
                window.acquire_device("measurement", "measurement_panel")
            with self.assertRaisesRegex(DeviceOwnershipError, "calibration"):
                window.acquire_devices(("changer", "af_demag"), "queue_workflow")
            with patch.object(window._calibration_panel, "stop_autocal") as stop:
                self.assertTrue(window._confirm_shutdown(prompt=False))
                stop.assert_called_once_with()

    def test_default_no_comm_profile_runs_local_sweep_and_preserves_disk_settings(self):
        window = self.window()
        with patch.object(window._autocal, "_station_factory", side_effect=AssertionError("native station used")):
            passed = _check_instrument_monitor(window, self.app)
        panel = window._calibration_panel._autocal_panel
        self.assertTrue(passed, panel.prepare_notice_label.text())
        self.assertEqual(AppConfig.load(), self.config)

    def test_live_mount_challenge_requires_commissioning_acknowledgement_before_firing(self):
        self.enterContext(confirmed_relay_wiring())
        window = self.window()
        config = configured()
        config.general.nocomm = False
        window.config = config
        window._publish_autocal_snapshot()
        board = Mock()
        board.test_version.return_value = 91
        window._af_demag_backend = AfDemagBackendAdapter(config.af_demag, controller=board)
        window._wire_af_history_warnings()
        plan = window._autocal.preview(curve_request())
        with patch.object(window, "_confirm_af_commissioning", return_value=False) as confirm:
            with self.assertRaisesRegex(ValueError, "commissioning mode"):
                window._autocal.mount_challenge(plan)
            confirm.assert_called_once()
        with patch.object(window, "_confirm_af_commissioning", return_value=True) as confirm:
            self.assertTrue(window._autocal.mount_challenge(plan))
            confirm.assert_called_once()
        board.run_ramp.assert_not_called()

    def test_matching_recovery_uses_owned_token_and_refuses_competitors(self):
        window = self.window()
        self.config.general.nocomm = False
        window.config = self.config
        window._publish_autocal_snapshot()
        window._autocal._pending = lambda: {
            "family": "station_diagnostic", "token": "durable",
            "plan": {"action": "autocal_af_verify"},
        }
        with self.assertRaisesRegex(DeviceOwnershipError, "Verify safe state"):
            window.acquire_device("changer", "dc_motors_panel")
        peer = window._ownership.acquire("squid", "other_diagnostic")
        try:
            with self.assertRaises(CalibrationPreconditionError):
                with window._autocal._claim(Operation.RECOVER):
                    self.fail("Recovery acquired with a competing owner")
        finally:
            peer.release()
        with window._autocal._claim(Operation.RECOVER) as (_, token):
            with window._acquire_autocal_station(("measurement", "changer"), Operation.RECOVER, token):
                self.assertEqual(window._autocal_owner_blocker(Operation.RECOVER, token), "")
                self.assertIn("in use", window._autocal_owner_blocker(Operation.RECOVER, "another"))
        self.assertIsNone(window._ownership.owner_of("changer"))

    def test_other_native_fault_refuses_calibration_even_without_a_pending_journal(self):
        window = self.window()
        window.config.general.nocomm = False
        window._publish_autocal_snapshot()
        window._autocal._pending = lambda: None
        window._measurement_backend = SimpleNamespace(has_unresolved_rotation_fault=True)
        with self.assertRaisesRegex(CalibrationPreconditionError, "pulse or rotation safe state"):
            with window._autocal._claim(Operation.RUN):
                self.fail("Calibration claimed a station with an unresolved rotation")

    def test_durable_calibration_gates_admit_matching_recovery_owners_only(self):
        window = self.window()
        self.config.general.nocomm = False
        window.config = self.config
        window._publish_autocal_snapshot()
        window._vacuum_backend = SimpleNamespace(can_recover_pending=True)
        window._dc_motor_backend = SimpleNamespace(can_recover_pending=True)
        pending = {"family": "station_diagnostic", "plan": {"action": "autocal_af_verify"}}
        window._autocal._pending = lambda: pending
        reason = "Verify safe state"
        for gate in ("recovery", "intent"):
            with self.subTest(gate=gate):
                window.acquire_device("vacuum", "vacuum_panel").release()
                window.acquire_device("changer", "dc_motors_panel").release()
                with self.assertRaisesRegex(DeviceOwnershipError, reason):
                    window.acquire_device("measurement", "measurement_panel")
                window._vacuum_backend.can_recover_pending = False
                with self.assertRaisesRegex(DeviceOwnershipError, reason):
                    window.acquire_devices(("vacuum", "changer"), "vacuum_panel")
                self.assertIsNone(window._ownership.owner_of("changer"))
                window._vacuum_backend.manual_mcc_release_available = True
                window.acquire_device("vacuum", "vacuum_panel").release()
                window._vacuum_backend.manual_mcc_release_available = False
                window._vacuum_backend.can_recover_pending = True
                pending = None
                if gate == "recovery":
                    self.write_intent(self.config, self.config)
                    reason = "reconciliation"

        window._measurement_backend = SimpleNamespace(_durable_fault_family=lambda: "af", has_unresolved_hardware_fault=True)
        window.acquire_devices(("measurement", "changer", "af_demag", "irm"), "irm_panel").release()
        window._dc_motor_backend._safety_store = SimpleNamespace(pending=lambda: {
            "family": "station_diagnostic", "profile": {"helper": HELPER}, "plan": {"action": "transverse_probe_scan"},
        })
        window.acquire_device("transverse_probe", HELPER).release()
        with self.assertRaisesRegex(DeviceOwnershipError, reason):
            window.acquire_devices(("changer", "af_demag"), HELPER)

    def test_companion_exposes_and_dispatches_only_stop(self):
        window = self.window()
        progress = dict(coil="axial", state="sweeping", point=1, total=3, simulated=True, points=[])
        panel = window._calibration_panel
        bridge = Mock(control_enabled=True)
        window._companion = bridge
        self.addCleanup(setattr, window, "_companion", None)
        with (
            patch.object(panel, "autocal_can_stop", return_value=True),
            patch.object(panel, "autocal_companion_status", return_value=progress),
            patch.object(panel, "stop_autocal") as stop,
        ):
            state = window._companion_state()[1]
            self.assertEqual(state["instrument"]["af_calibration"], progress)
            self.assertEqual([action for action in state["allowed_commands"] if "af_calibration" in action],
                             ["stop_af_calibration"])
            with self.assertRaises(KeyError):
                window._dispatch_companion_command("start_af_calibration")
            window._dispatch_companion_command("stop_af_calibration")
            stop.assert_called_once_with()
            bridge.control_enabled = False
            with self.assertRaises(RuntimeError):
                window._dispatch_companion_command("stop_af_calibration")
            bridge.control_enabled = True
            window._shutdown_cleanup_requested = True
            self.assertNotIn("stop_af_calibration", window._companion_state()[1]["allowed_commands"])
            stop.assert_called_once_with()

    def test_active_verification_only_accepts_its_matching_durable_token_and_coil(self):
        window = self.window()
        window.config.general.nocomm = False
        window._publish_autocal_snapshot()
        pending = None
        window._autocal._pending = lambda: pending
        with window._autocal._claim(Operation.RUN):
            pending = {"family": "station_diagnostic", "token": "durable",
                       "plan": {"action": "autocal_af_verify", "coil": "AXIAL"}}
            reason = window._autocal.af_admission_reason
            self.assertIn("Verify station safe state", reason("axial"))
            self.assertIn("Verify station safe state", reason("axial", station_token="another"))
            self.assertIn("Verify station safe state", reason("transverse", station_token="durable"))
            self.assertEqual(reason("axial", station_token="durable"), "")

    def write_intent(self, old, new):
        path = AppConfig.default_path().parent / "calibrations" / "autocal" / "apply-intent.json"
        path.parent.mkdir(parents=True, exist_ok=True)
        write_object(path, {"schema": INTENT_SCHEMA, "old_config_sha256": digest(asdict(old)),
                            "new_config_sha256": digest(asdict(new))})
        return path

    def test_cancelled_apply_reconciles_disk_and_startup_clears_old_intent(self):
        restored = deepcopy(self.config)
        restored.af_demag.axial_calibration_record_id = "fixture"
        path = self.write_intent(self.config, restored)
        window = self.window()
        self.assertFalse(path.exists())
        self.write_intent(self.config, restored)
        with patch.object(window._sequence, "confirm_discard_changes", return_value=False):
            self.assertFalse(window._restore_settings_and_close(restored))
        self.assertEqual(AppConfig.load(), self.config)
        self.assertFalse(path.exists())

    def test_mismatched_intent_blocks_af_and_only_exact_apply_config_can_close(self):
        self.enterContext(confirmed_relay_wiring())
        window = self.window()
        restored = deepcopy(self.config)
        restored.af_demag.axial_max_mT = 20.
        path = self.write_intent(self.config, restored)
        wrong = deepcopy(restored)
        wrong.af_demag.axial_max_mT = 10.
        self.assertTrue(window._operating_mode_change_blocker(True, restored=wrong))
        adapter = object.__new__(AfDemagBackendAdapter)
        adapter._cfg = self.config.af_demag
        adapter._controller = Mock()
        adapter.set_af_admission(window._autocal.af_admission_reason)
        with self.assertRaisesRegex(HardwareError, "reconciliation"):
            adapter._apply_verified_ramp(SimpleNamespace(coil="axial"), cancelled=None)
        adapter._controller.run_ramp.assert_not_called()
        self.assertTrue(window._restore_settings_and_close(restored))
        self.assertEqual(AppConfig.load(), restored)
        self.assertTrue(path.exists())
