"""Exercise the guarded controller against an ADwin timer-process fake."""

from dataclasses import asdict
import json
import os
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from rapidpy_common import af_history
from rapidpy_common.adwin_af import AdwinAFController, AdwinBoardConfig, AdwinCoilLimits, AdwinRampRequest
from rapidpy_common.af_readback_guard import AfReadbackAbort, accepted_guard, simulate_guarded_peak
from rapid_main.config import AppConfig
from rapid_main.hardware_contracts import build_measurement_backend
from tests.af_fakes import configured_af


class RampFake:
    def __init__(self, scale, *, nominal_limit=.8):
        self.now = 0.
        self.running = False
        self.relays = 0
        self.polls = 0
        self.drive = 0.
        self.scale = scale
        self.traffic = []
        self.bulk_reads = []
        self.fpars = {}
        controller = self.controller = object.__new__(AdwinAFController)
        controller.board = AdwinBoardConfig()
        controller.limits = AdwinCoilLimits(axial_ramp_max=nominal_limit)
        controller._dll = SimpleNamespace(ADB_Start=self.start, ADB_Stop=self.stop)
        controller._raise_if_error = Mock()
        controller.boot_board = lambda: self.traffic.append(("boot",))
        controller.clear_all_processes = lambda: self.traffic.append(("clear",))
        controller.load_process = lambda: self.traffic.append(("load",))
        controller.set_digout = self.set_relays
        controller.get_digout = lambda: self.relays
        controller.set_par = lambda index, value: self.traffic.append(("Par", index, value))
        controller.set_fpar = self.set_fpar
        controller.get_par = self.get_par
        controller.get_fpar = self.get_fpar
        controller.set_dac = lambda channel, value: self.traffic.append(("DAC", channel, value))
        controller.get_data_long = self.get_data

    def set_relays(self, word):
        self.relays = word
        self.traffic.append(("relay", word))

    def set_fpar(self, index, value):
        self.fpars[index] = value
        self.traffic.append(("FPar", index, value))

    def start(self, process, device):
        self.running = True
        self.traffic.append(("start", process, device))
        return 0

    def stop(self, process, device):
        self.running = False
        self.traffic.append(("stop", process, device))
        return 0

    def get_par(self, index):
        self.traffic.append(("read_par", index))
        if index == 4:
            self.polls += 1
            # The nominal peak is independent of the absolute overramp limit.
            # An under-reading board keeps increasing the drive to the latter.
            limit = self.fpars[36] if self.scale < 1 else self.fpars[35]
            step = self.fpars[31] / 10000
            self.drive = min(self.polls * .4, limit + step)
            if self.polls == 3:
                self.running = False
                return 7
            return 2
        if index < 0:
            return int(index == -99 and self.running)
        return {5: 122, 6: 122, 7: 30, 8: 60}[index]

    def get_fpar(self, index):
        return {4: self.scale * self.drive, 5: self.drive, 32: 1., 6: .0001, 7: 100.}[index]

    def get_data(self, number, first, count):
        assert not self.running
        self.bulk_reads.append((number, first, count, self.traffic[-1]))
        return [32768] * count

    def sleep(self, duration):
        self.traffic.append(("sleep", duration))
        self.now += duration


class AfReadbackGuardTests(unittest.TestCase):
    request = AdwinRampRequest(1., 1., .5, 100., .5, "axial", ramp_mode=2, hold_ms=100, io_rate_hz=10000.)

    def run_fake(self, board, *, guard=None, warning=None, capture=True, writer=None):
        controller = board.controller
        with (patch("rapidpy_common.adwin_af.time.sleep", side_effect=board.sleep),
              patch("rapidpy_common.adwin_af.time.monotonic", side_effect=lambda: board.now),
              patch.object(af_history, "_WRITER", writer or Mock()),
              patch.dict(os.environ, {"RAPID_AF_HISTORY_DISABLED": "0"})):
            return af_history.run_observed(controller, controller.run_ramp, self.request, source="rapid_main",
                                           operation="treatment", guard=guard, capture_waveform=capture, warning=warning)

    def test_underreading_aborts_through_verified_safe_field_and_records_cause(self):
        board = RampFake(.6, nominal_limit=5.)
        guard = accepted_guard(asdict(configured_af()), "axial", 100.)
        writer = Mock()
        with self.assertRaisesRegex(AfReadbackAbort, "monitor too low"):
            self.run_fake(board, guard=guard, writer=writer)
        self.assertTrue(board.controller.last_safe_field_recovery["safe_state_confirmed"])
        self.assertEqual(board.relays, 0)
        self.assertEqual(board.bulk_reads, [])
        self.assertEqual([event for event in board.traffic if event[0] == "DAC"], [("DAC", 1, 0.), ("DAC", 2, 0.)])
        observed = writer.submit.call_args.args[0].metadata
        self.assertEqual(observed["outcome"], "aborted")
        self.assertIn("monitor too low", observed["guard_trip"])

    def test_zero_readback_still_cannot_overdrive_with_plausibility_disabled(self):
        board = RampFake(0., nominal_limit=5.)
        cfg = configured_af(axial_max_mT=80., guard_enabled=False)
        guard = accepted_guard(asdict(cfg), "axial", 100.)
        result = self.run_fake(board, guard=guard)
        self.assertEqual(guard.cap_v, .8)
        self.assertLessEqual(result.ramp_peak_v, guard.cap_v)
        self.assertLess(board.fpars[36], .8)
        self.assertLessEqual(board.fpars[35], board.fpars[36])

    def test_healthy_ramp_retains_head_par_and_timing_traffic_byte_for_byte(self):
        board = RampFake(1.)
        guard = accepted_guard(asdict(configured_af()), "axial", 100.)
        self.run_fake(board, guard=guard)
        actual = json.dumps(board.traffic, separators=(",", ":")).encode()
        # Captured from 6e7635a with the same fake and pre-bounded drive settings.
        expected = (
            b'[["boot"],["boot"],["relay",1],["sleep",1.0],["clear"],["sleep",0.3],["load"],["FPar",31,1.0],["FPar",32,1.0],'
            b'["FPar",33,0.5],["FPar",34,100.0],["FPar",35,0.5],["FPar",36,0.8],["FPar",37,10.0],'
            b'["Par",31,2],["Par",32,1],["Par",33,1],["Par",34,4000],["Par",35,5],["Par",36,10],'
            b'["Par",37,50],["Par",38,1],["sleep",0.3],["start",1,1],["sleep",0.1],'
            b'["sleep",0.2],["read_par",4],["sleep",0.2],["read_par",4],["sleep",0.2],["read_par",4],'
            b'["sleep",0.3],["sleep",0.2],["read_par",5],["read_par",6],["read_par",7],["read_par",8],'
            b'["clear"],["sleep",0.3]]'
        )
        self.assertEqual(actual, expected)
        self.assertEqual(board.bulk_reads, [(31, 1, 120, ("read_par", 8)), (32, 1, 120, ("read_par", 8))])

    def test_failed_monitor_buffer_warns_without_failing_firing(self):
        board = RampFake(1.)
        board.controller.get_data_long = Mock(side_effect=OSError("buffer transport failed"))
        writer, warning = Mock(), Mock()
        with self.assertLogs(af_history.__name__, "WARNING"):
            result = self.run_fake(board, guard=accepted_guard(asdict(configured_af()), "axial", 100.),
                                   warning=warning, writer=writer)
        self.assertEqual(result.in_count, 112)
        observed = writer.submit.call_args.args[0].metadata
        self.assertEqual(observed["outcome"], "ok")
        self.assertIn("buffer transport failed", observed["monitor_capture_warning"])
        self.assertEqual(board.traffic[-2:], [("clear",), ("sleep", .3)])
        self.assertIn("monitor capture unavailable", warning.call_args_list[0].args[0])

    def test_simulation_uses_transfer_and_rejects_an_unaccepted_coil(self):
        cfg = AppConfig(af_demag=configured_af())
        cfg.general.nocomm = True
        cfg.motion.sample_top, cfg.motion.sample_bottom = 4000, 1000
        simulator = build_measurement_backend(cfg)
        simulator.set_demag_step("AFZ50")
        guard = accepted_guard(asdict(cfg.af_demag), "axial", 100.)
        with self.assertRaisesRegex(AfReadbackAbort, "monitor too low"):
            simulate_guarded_peak(guard, .5, monitor_scale=.6)
        cfg.af_demag.axial_drive_calibration = []
        with self.assertRaisesRegex(ValueError, "Accepted axial AF"):
            simulator.set_demag_step("AFZ50")
