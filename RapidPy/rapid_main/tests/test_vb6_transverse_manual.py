from types import SimpleNamespace
import unittest
from unittest.mock import Mock

from rapid_main.transverse import TransverseSample
from rapid_main.transverse_manual import TypedPeakMeter, zero_at_measured_peak
from rapidpy_common.hardware import HardwareError, MotorSerialClient


class LegacyTransverseTest(unittest.TestCase):
    def test_typed_readings_are_marked_and_field_off_precedes_peak_prompt(self):
        events = []

        def ask(phase, cancelled):
            events.append(phase)
            return {"baseline": 0.02, "peak": 12.5}[phase]

        meter = TypedPeakMeter(ask, cancelled=lambda: False, low_field_check=lambda: events.append("verify off"))
        meter.connect(timeout_s=1)
        meter.set_mode(1)
        meter.reset_peak()
        samples = [meter.read(wait_for_new_data=True, sample_timeout_s=1) for _ in range(2)]
        self.assertEqual(events, ["baseline", "verify off", "peak"])
        self.assertEqual([(row.value, row.units_label, row.source) for row in samples],
                         [(0.02, "mT", "operator_entry"), (12.5, "mT", "operator_entry")])

    def test_turning_zero_uses_legacy_command_order_and_bounded_readback(self):
        motor = MotorSerialClient()
        motor.read_position = Mock(side_effect=[100, 0, 0])
        motor.query_ascii = Mock(return_value="ACK")
        axis = SimpleNamespace(address=16, motor_id=2)
        self.assertEqual(motor.relabel_turning_zero(axis), 0)
        self.assertEqual([item.args[0] for item in motor.query_ascii.call_args_list],
                         ["@16 145", "@16 11 10  0", "@16 165 1802"])
        motor.read_position = Mock(return_value=100)
        with self.assertRaisesRegex(HardwareError, "nine counts"):
            motor.relabel_turning_zero(axis)

    def test_relabel_requires_original_verified_scan_and_moves_first(self):
        events = []
        result = SimpleNamespace(
            best=TransverseSample(30, 30.1, 22), samples=[TransverseSample(60, 60.1, 9)],
            plan=object(), record_id="verified-scan",
        )
        station = Mock()
        station.config.general.operator = "operator"
        station._move.side_effect = lambda *_args: events.append("move") or 30.1
        station.client.relabel_turning_zero.side_effect = lambda _axis: events.append("relabel") or 0

        def stationary(observations):
            if events:
                observations.append({"stationary_axes": {"turning": [{"position_raw": 0}]}})
                return -2500, 0
            return -2500, 60.1

        def transaction(operation, run, previous_scan):
            self.assertIs(previous_scan, result)
            self.assertEqual(operation["scan_record"], "verified-scan")
            return run([], "token"), "record", "readback.json"

        station._stationary.side_effect = stationary
        station._transaction.side_effect = transaction
        self.assertEqual(zero_at_measured_peak(station, result, cancelled=lambda: False, progress=lambda _: None), 0)
        self.assertEqual(events, ["move", "relabel"])
