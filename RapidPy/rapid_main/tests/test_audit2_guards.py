import unittest
from unittest.mock import patch

from rapid_main.af_thermal import AfThermalProtection
from rapid_main.config import AfDemagConfig, AppConfig, VacuumConfig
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

    def test_mcc_vacuum_refuses_every_configured_instrument_port(self):
        config = AppConfig()
        config.susceptibility.port = "COM7"
        config.motor_station.ports["updown"] = "COM5"
        config.hirst_meter_profile = {"serial_port": 9}
        config.vacuum.mcc_outputs = {"pump": [0, 1, 5], "valve": [0, 1, 6]}
        ports = config.instrument_serial_ports()
        ports.pop("vacuum")
        with patch("rapid_main.diagnostic_services.VacuumBackendAdapter") as adapter:
            for name, port in ports.items():
                with self.subTest(instrument=name):
                    config.vacuum.port = r" \\.\com0" + port[3:] + " "
                    with self.assertRaisesRegex(HardwareUnavailableError, name):
                        build_vacuum_backend(config.vacuum, instrument_ports=ports, allow_simulation_fallback=True)
            adapter.assert_not_called()
            config.vacuum.port = "COM19"
            self.assertIs(build_vacuum_backend(config.vacuum, instrument_ports=ports), adapter.return_value)


if __name__ == "__main__":
    unittest.main()
