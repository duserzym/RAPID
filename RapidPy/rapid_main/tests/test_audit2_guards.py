import unittest
from unittest.mock import patch

from rapid_main.af_thermal import AfThermalProtection
from rapid_main.config import AfDemagConfig, VacuumConfig
from rapid_main.diagnostic_services import HardwareUnavailableError, build_vacuum_backend


class _HotDaq:
    def analog_input(self, channel, voltage_range):
        return 6.0  # 6 V * 58.86 - 289.6 = 63.6 C


class AuditGuardTests(unittest.TestCase):
    def test_hot_coils_fail_closed_after_the_wait_limit(self):
        cfg = AfDemagConfig(temperature_inputs=[[0, 0, 1]], temperature_max_wait_s=3)
        notices = []
        guard = AfThermalProtection(cfg, daq_factory=lambda board: _HotDaq(),
                                    notify=notices.append, sleep=lambda s: None)
        with self.assertRaisesRegex(RuntimeError, "did not cool"):
            guard.wait_before_ramp()
        self.assertIn("paused", notices[0])

    def test_vacuum_never_opens_the_squid_port(self):
        with self.assertRaisesRegex(HardwareUnavailableError, "SQUID port"):
            build_vacuum_backend(VacuumConfig(port="com1"), squid_port="COM1")


if __name__ == "__main__":
    unittest.main()
