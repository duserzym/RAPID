from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, call

from rapid_main.daq_diagnostics import DaqDiagnostics, read_daq_channels
from rapidpy_common.hardware_safety import HardwareSafetyError, HardwareSafetyStore
from rapidpy_common.mcc_daq import MccDaq, MccError


class InjectedScanDll:
    stopped = False
    started = False
    fail_stop = False

    def __init__(self):
        self.events = []

    def cbGetBoardName(self, board, name):
        name.value = b"Injected USB-234"
        return 0

    def cbGetIOStatus(self, board, status, count, index, function):
        status._obj.value = 0
        count._obj.value = 3 if self.started else 0
        return 0

    def cbWinBufAlloc(self, count):
        self.events.append(("allocate", count))
        return 123

    def cbAInScan(self, board, low, high, count, rate, mode, buffer, flags):
        self.events.append(("scan", board, low, high, count, rate._obj.value, mode, buffer, flags))
        self.started = True
        rate._obj.value = 999
        return 0

    def cbWinBufToArray(self, handle, words, start, count):
        words[:] = [11, 22, 33]
        self.events.append(("copy", handle, start, count))
        return 0

    def cbStopIOBackground(self, board, function):
        self.events.append(("stop", board, function))
        return int(self.fail_stop)

    def cbWinBufFree(self, handle):
        self.events.append(("free", handle))
        return 0


class DaqDiagnosticTest(unittest.TestCase):
    def test_background_scan_order_and_driver_selected_rate(self):
        dll = InjectedScanDll()
        daq = MccDaq(0, dll=dll)
        self.assertEqual(dll.events, [])
        self.assertEqual(daq.scan_analog_input(2, 100, 3, 1000, cancelled=lambda: False, timeout_s=1),
                         (999, (11, 22, 33)))
        self.assertEqual(dll.events, [
            ("allocate", 3), ("scan", 0, 2, 2, 3, 1000, 100, 123, 1),
            ("copy", 123, 0, 3), ("stop", 0, 1), ("free", 123),
        ])

    def test_cancel_retains_buffer_until_stop_can_be_verified(self):
        dll = InjectedScanDll()
        daq = MccDaq(0, dll=dll)
        dll.fail_stop = True
        with self.assertRaisesRegex(MccError, "cbStopIOBackground"):
            daq.scan_analog_input(2, 100, 3, 1000, cancelled=lambda: dll.started, timeout_s=1)
        self.assertNotIn(("free", 123), dll.events)
        dll.fail_stop = False
        daq.release_analog_scan()
        self.assertEqual(dll.events[-2:], [("stop", 0, 1), ("free", 123)])

    def test_channel_catalog_and_read_ownership(self):
        ini = Path(__file__).resolve().parents[3] / "VB6" / "settings" / "Paleomag_v3.INI"
        channels = read_daq_channels(ini)
        daq = Mock()
        daq.analog_input.return_value = 1.25
        owns_station = Mock(return_value=False)
        with tempfile.TemporaryDirectory() as root:
            service = DaqDiagnostics(channels, mcc_factory=lambda board: daq, adwin=None,
                                     owns_station=owns_station, store=HardwareSafetyStore(Path(root) / "safety.json"))
            with self.assertRaises(HardwareSafetyError):
                service.read("AI-0-CH2")
            daq.analog_input.assert_not_called()
            owns_station.return_value = True
            self.assertEqual(service.read("AI-0-CH2"), 1.25)
            daq.analog_input.assert_called_once_with(2, 100)

    def test_station_vacuum_and_cooler_outputs_use_read_only_aux_bits(self):
        ini = Path(__file__).resolve().parents[3] / 'VB6' / 'settings' / 'Paleomag_v3.INI'
        daq = Mock(spec=MccDaq)
        daq.digital_input.side_effect = [1, 0, 1]
        factory = Mock(return_value=daq)
        with tempfile.TemporaryDirectory() as root:
            service = DaqDiagnostics(read_daq_channels(ini), mcc_factory=factory, adwin=None,
                                     owns_station=lambda: True, store=HardwareSafetyStore(Path(root) / 'safety.json'))
            self.assertEqual([service.read(f'DO-0-CH{bit}') for bit in (5, 6, 2)], [1, 0, 1])
        factory.assert_called_once_with(0)
        self.assertEqual(daq.mock_calls, [call.digital_input(1, bit) for bit in (5, 6, 2)])
