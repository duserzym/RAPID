"""Standalone MS2 bench coverage using an in-memory serial device."""
from __future__ import annotations

from collections import deque
import csv
from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from PySide6 import QtCore, QtTest, QtWidgets

from rapid_main.susceptibility_transport import SusceptibilitySerialClient, SusceptibilityTransportError
from rapidpy_common.bartington import MS2ProbeResult, probe_ms2
from susceptibility_meter.app import MeterWindow
from susceptibility_meter.meter import (
    CGS_TO_SI, CGS_UNITS, Measurement, MeasurementCsv, MeterReading, MeterSettings, zero_settle_timeout,
)


class FakeClock:
    def __init__(self):
        self.seconds = 0.0
        self.sleeps = []

    def __call__(self):
        return self.seconds

    def sleep(self, seconds):
        self.sleeps.append(seconds)
        self.seconds += seconds


class FakeSerial:
    def __init__(self, responses, **settings):
        self.settings = settings
        self.port = settings["port"]
        self.rts = True
        self.dtr = False
        self.is_open = self.port is not None
        self.responses = deque(responses)
        self.reply = b""
        self.calls = []

    def open(self):
        self.calls.append(("open", self.port, self.rts, self.dtr))
        self.is_open = True

    def close(self):
        self.calls.append("close")
        self.is_open = False

    def reset_output_buffer(self):
        self.calls.append(("purge TX", self.rts))

    def reset_input_buffer(self):
        self.calls.append("purge RX")
        self.reply = b""

    def write(self, data):
        self.calls.append(data)
        self.reply = self.responses.popleft()
        return len(data)

    def read(self, count):
        self.calls.append(("read", count))
        data, self.reply = self.reply[:count], self.reply[count:]
        return data


class TestMeterTransport(unittest.TestCase):
    def make_client(self, responses, framing="1200,N,8,2", scale_factor=1.0):
        clock = FakeClock()
        trace = Mock()
        config = MeterSettings(framing=framing, scale_factor=scale_factor).transport_config()
        client = SusceptibilitySerialClient(config, clock=clock, sleep=clock.sleep, raw_trace=trace)
        factory = Mock(side_effect=lambda **settings: FakeSerial(responses, **settings))
        with patch("rapid_main.susceptibility_transport.serial.Serial", factory):
            factory.assert_not_called()
            client.connect()
        return client, client._serial, clock, trace

    def test_vb6_open_setup_and_first_measurement(self):
        client, serial, clock, trace = self.make_client([b"+0001\r", b"-0125\r", b"+0002\r"], scale_factor=0.1)
        self.assertEqual(serial.settings, dict(
            port=None, baudrate=1200, parity="N", bytesize=8, stopbits=2,
            timeout=0, write_timeout=0.1, xonxoff=False, rtscts=False, dsrdtr=False,
        ))
        self.assertEqual(serial.calls, [("open", "COM6", False, True)])
        serial.rts = True
        self.assertEqual(client.measure_with_reply(), (-12.5, "-0125\r"))
        self.assertAlmostEqual(client.measurement_lag_s, 0.6)
        self.assertEqual(clock.sleeps, [0.1] * 6 + [0.5] + [0.1] * 6)
        exchange = [("purge TX", False), "purge RX", b"M\r"] + [("read", 1)] * 6
        self.assertEqual(serial.calls[1:], exchange * 2)
        self.assertAlmostEqual(client.measure(), 0.2)
        self.assertEqual(serial.calls[1:], exchange * 3)
        self.assertEqual([event.args for event in trace.call_args_list], [
            ("TX", b"M\r"), ("RX", b"+0001\r"), ("TX", b"M\r"),
            ("RX", b"-0125\r"), ("TX", b"M\r"), ("RX", b"+0002\r"),
        ])

    def test_edited_framing_and_explicit_calibration(self):
        client, serial, clock, _ = self.make_client([b" 12.5\r", b" 12.0\r"], framing="9600, e, 7, 1")
        self.assertEqual([serial.settings[k] for k in ("baudrate", "parity", "bytesize", "stopbits")],
                         [9600, "E", 7, 1])
        self.assertAlmostEqual(client.calibrate_lag(), 0.6)
        self.assertEqual(client.measure(), 12.0)
        self.assertNotIn(0.5, clock.sleeps)
        self.assertEqual(serial.calls.count(b"M\r"), 2)

    def test_silent_zero_waits_and_sends_only_z(self):
        client, serial, clock, trace = self.make_client([b"", b"OK\r"])
        self.assertEqual(client.zero(settle_timeout_s=2.0), "")
        self.assertGreaterEqual(clock.seconds, 2.0)
        self.assertEqual(serial.calls[1:4], [("purge TX", False), "purge RX", b"Z\r"])
        trace.assert_called_once_with("TX", b"Z\r")
        self.assertEqual(client.zero(settle_timeout_s=2.0), "OK\r")

    def test_invalid_readings_fail_without_a_second_command(self):
        cases = (
            (b"", "empty response"),
            (b"1234", "unterminated"),
            (b"\xff\r", "non-ASCII"),
            (b"123x\r", "non-numeric"),
            (b"1_234\r", "non-numeric"),
            (b"1e9999\r", "non-finite"),
        )
        for raw, error in cases:
            with self.subTest(raw=raw):
                client, serial, clock, trace = self.make_client([raw])
                with self.assertRaisesRegex(SusceptibilityTransportError, error):
                    client.measure()
                self.assertIsNone(client.measurement_lag_s)
                self.assertEqual(serial.calls.count(b"M\r"), 1)
                if raw:
                    trace.assert_called_with("RX", raw)
                if not raw.endswith(b"\r"):
                    self.assertAlmostEqual(clock.seconds, 31.0, delta=0.11)

    def test_bad_zero_reply_fails_closed(self):
        client, _, _, _ = self.make_client([b"garbage\r"])
        with self.assertRaisesRegex(SusceptibilityTransportError, "Unexpected susceptibility zero reply"):
            client.zero(settle_timeout_s=2.0)

    def test_probe_requires_a_signed_reading_and_returns_matching_framing(self):
        trace = Mock()
        line = Mock()
        line.write.return_value = 2
        line.read_until.side_effect = [b"M\r", b"1234\r", b"-0192\r"]
        context = Mock()
        context.__enter__ = Mock(return_value=line)
        context.__exit__ = Mock(return_value=False)
        with patch("rapidpy_common.bartington.serial.Serial", return_value=context):
            result = probe_ms2("COM7", preferred="9600,N,8,2", raw_trace=trace)
        self.assertEqual(result, MS2ProbeResult("1200,N,7,2", b"-0192\r"))
        self.assertEqual(line.port, "COM7")
        self.assertEqual([call.args for call in line.write.call_args_list], [(b"M\r",)] * 3)
        trace.assert_called_with("RX", b"-0192\r")


class TestMeterData(unittest.TestCase):
    def test_legacy_ini_preserves_its_port_and_calibration(self):
        repo = Path(__file__).resolve().parents[3]
        self.assertEqual(MeterSettings.from_ini(repo / "VB6/settings/Paleomag_v3.INI"), MeterSettings(port="COM7"))

    def test_silent_zero_allows_vendor_cycle_time_on_both_ranges(self):
        self.assertEqual(zero_settle_timeout("CGS", "1.0"), 2.2)
        self.assertEqual(zero_settle_timeout("SI", "1.0"), 2.5)
        self.assertEqual(zero_settle_timeout("CGS", "0.1"), 13)
        self.assertEqual(zero_settle_timeout("SI", "0.1"), 16)

    def test_bartington_air_correction_vb6_moment_factor_and_csv(self):
        settings = MeterSettings(scale_factor=2.0)
        timestamp = datetime(2026, 12, 11, 12, tzinfo=timezone.utc)
        sample = MeterReading(timestamp, 120 * settings.scale_factor, "+0120\r")
        air = MeterReading(timestamp, 10 * settings.scale_factor, "+0010\r")
        reading = Measurement.from_readings(sample, settings, "CGS", "1.0", air)
        # OM0408 subtracts half the final air reading. VB6 multiplies the
        # scaled, baseline-subtracted CGS reading by the moment factor.
        self.assertAlmostEqual(reading.value_cgs, (240 - 10) * 0.0000097914)
        self.assertAlmostEqual(reading.drift_cgs, 10 * 0.0000097914)
        self.assertAlmostEqual(reading.value_si, reading.value_cgs * CGS_TO_SI)
        high_sensitivity = Measurement.from_readings(sample, settings, "CGS", "0.1", air)
        self.assertAlmostEqual(high_sensitivity.value_cgs, reading.value_cgs * 0.1)
        from_si = Measurement.from_readings(sample, settings, "SI", "0.1", air)
        self.assertAlmostEqual(from_si.value_si, 230 * 1e-6 * 0.0000097914)

        with TemporaryDirectory() as directory:
            path = Path(directory) / "run.csv"
            logger = MeasurementCsv(path)
            try:
                logger.write(reading)
                logger.write(Measurement.from_readings(sample, settings, "CGS", "1.0"))
                with path.open(newline="", encoding="utf-8") as stream:
                    corrected, direct = list(csv.DictReader(stream))
            finally:
                logger.close()
        self.assertEqual(corrected["timestamp"], "2026-12-11T12:00:00.000+00:00")
        self.assertEqual(corrected["raw_reply"], "+0120\r")
        self.assertEqual(corrected["final_air_reply"], "+0010\r")
        self.assertEqual(corrected["units"], CGS_UNITS)
        self.assertEqual(corrected["range"], "1.0")
        self.assertAlmostEqual(float(corrected["value"]), reading.value_cgs)
        self.assertAlmostEqual(float(corrected["drift"]), reading.drift_cgs)
        self.assertEqual(direct["drift"], "")


class TestMeterWindow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.qt = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        self.preferences = QtCore.QSettings(str(self.directory / "app.ini"), QtCore.QSettings.Format.IniFormat)

    def wait_until(self, predicate):
        for _ in range(200):
            if predicate():
                return
            QtTest.QTest.qWait(10)
        self.fail("Timed out waiting for the fake meter.")

    def test_construct_has_no_serial_open_and_remembers_port(self):
        factory = Mock(side_effect=AssertionError("serial client constructed during startup"))
        ports = [
            SimpleNamespace(device="COM7", description="PCI serial port"),
            SimpleNamespace(device="COM18", description="USB adapter"),
        ]
        window = MeterWindow(self.preferences, enumerate_ports=lambda: ports, client_factory=factory)
        self.addCleanup(window.close)
        self.assertEqual(window.port.currentData(), "COM6")
        self.assertIn("Currently unavailable", window.port.currentText())
        self.assertIn("PCI serial port", window.port.itemText(window.port.findData("COM7")))
        self.assertIn("USB adapter", window.port.itemText(window.port.findData("COM18")))
        self.assertFalse(window.measure_button.isEnabled())
        index = window.port.findData("COM7")
        window.port.setCurrentIndex(index)
        window.port.activated.emit(index)
        reopened = MeterWindow(self.preferences, enumerate_ports=lambda: [], client_factory=factory)
        self.addCleanup(reopened.close)
        self.assertEqual(reopened.port.currentData(), "COM7")
        factory.assert_not_called()

    def test_operator_clicks_run_drift_then_log_success_and_stop_on_error(self):
        clock = FakeClock()
        serial_devices = []

        def serial_factory(**settings):
            serial = FakeSerial([b"", b"+0001\r", b"+0120\r", b"+0010\r", b"+0121\r", b"bad\r"], **settings)
            serial_devices.append(serial)
            return serial

        def client_factory(config, raw_trace):
            return SusceptibilitySerialClient(
                config, serial_factory=serial_factory, clock=clock, sleep=clock.sleep, raw_trace=raw_trace,
            )

        window = MeterWindow(self.preferences, enumerate_ports=lambda: [], client_factory=client_factory)
        self.addCleanup(window.close)
        self.assertEqual(serial_devices, [])
        window.connect_button.click()
        self.wait_until(lambda: window.measure_button.isEnabled())
        serial = serial_devices[0]
        self.assertEqual(serial.calls, [])
        path = self.directory / "test.csv"
        with patch.object(QtWidgets.QFileDialog, "getSaveFileName", return_value=(str(path), "CSV (*.csv)")):
            window.csv_button.click()
        window.drift_button.click()
        self.assertEqual(serial.calls, [])
        for next_text in ("Measure sample", "Measure final air", "Drift correction…"):
            window.drift_button.click()
            self.wait_until(lambda: window.drift_button.isEnabled() and window.drift_button.text() == next_text)
        self.assertIn("Corrected reading", window.status.text())
        self.assertEqual(len(window.plot.readings), 1)
        window.interval.setValue(0)
        window.log_button.click()
        self.wait_until(lambda: "Disconnect before retrying" in window.status.text())
        self.assertFalse(window.log_button.isEnabled())
        self.assertEqual(window.reading.text(), "—")
        self.assertIn("b'bad\\r'", window.console.toPlainText())
        with path.open(newline="", encoding="utf-8") as stream:
            rows = list(csv.DictReader(stream))
        self.assertEqual([row["raw_reply"] for row in rows], ["+0120\r", "+0121\r"])
        self.assertEqual([call for call in serial.calls if isinstance(call, bytes)],
                         [b"Z\r"] + [b"M\r"] * 5)
        window.connect_button.click()
        self.wait_until(lambda: window.connect_button.text() == "Connect")
        self.assertFalse(serial.is_open)

    def test_timed_run_stops_before_the_next_interval(self):
        clock = FakeClock()
        writes = []

        class TimedSerial(FakeSerial):
            def write(self, data):
                writes.append(data)
                return super().write(data)

        def client_factory(config, raw_trace):
            return SusceptibilitySerialClient(
                config, serial_factory=lambda **kwargs: TimedSerial([b"+0001\r", b"+0120\r"], **kwargs),
                clock=clock, sleep=clock.sleep, raw_trace=raw_trace,
            )

        window = MeterWindow(self.preferences, enumerate_ports=lambda: [], client_factory=client_factory)
        self.addCleanup(window.close)
        window.connect_button.click()
        self.wait_until(lambda: window.measure_button.isEnabled())
        path = self.directory / "timed.csv"
        with patch.object(QtWidgets.QFileDialog, "getSaveFileName", return_value=(str(path), "CSV (*.csv)")):
            window.csv_button.click()
        window.log_mode.setCurrentText("Timed")
        window.duration.setValue(1)
        window.interval.setValue(10)
        window.log_button.click()
        self.wait_until(lambda: window.log_button.text() == "Start logging")
        with path.open(newline="", encoding="utf-8") as stream:
            self.assertEqual([row["raw_reply"] for row in csv.DictReader(stream)], ["+0120\r"])
        self.assertEqual(writes, [b"M\r"] * 2)
        window.connect_button.click()
        self.wait_until(lambda: window.connect_button.text() == "Connect")

    def test_communication_check_saves_confirmed_settings(self):
        window = MeterWindow(self.preferences, enumerate_ports=lambda: [])
        self.addCleanup(window.close)
        window.port.setCurrentIndex(window.port.findData("COM6"))
        with patch("susceptibility_meter.app.probe_ms2", return_value=MS2ProbeResult("1200,N,7,2", b"+0012\r")):
            window.test_button.click()
            self.wait_until(lambda: "MS2 replied on COM6" in window.status.text())
        self.assertEqual(window.framing.text(), "1200,N,7,2")
        self.assertEqual(self.preferences.value("port"), "COM6")
        self.assertEqual(self.preferences.value("framing"), "1200,N,7,2")
