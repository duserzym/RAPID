from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from rapid_main.config import AppConfig, VacuumConfig
from rapid_main.dac import MccVacuumOutputs
from rapid_main.diagnostic_services import VacuumBackendAdapter
from rapid_main.legacy_ini import import_vb6_ini
from rapidpy_common.hardware_safety import HardwareSafetyError, HardwareSafetyStore
from rapidpy_common.queue_safety import QueueSafetyStore, QueueWorkflowSession


class MccVacuumTest(unittest.TestCase):
    def manual_station(self):
        directory = self.enterContext(TemporaryDirectory())
        store = QueueSafetyStore(Path(directory) / 'safety.json')
        events = []

        class Daq:
            board = 0
            bits = {5: 1, 6: 1}
            stuck = None

            def digital_output(self, port, bit, high):
                pending = store.pending()
                if pending['family'] == 'queue':
                    assert pending['manual_vacuum_off']['status'] == 'pending'
                else:
                    assert pending['plan']['action'] == 'release'
                events.append(('write', port, bit, high))
                if bit != self.stuck:
                    self.bits[bit] = int(high)

            def digital_input(self, port, bit):
                events.append(('read', port, bit))
                return self.bits[bit]

        daq = Daq()
        config = VacuumConfig(port='', warn_threshold=0,
                              mcc_outputs={'pump': [0, 1, 5], 'valve': [0, 1, 6]})

        def adapter():
            backend = VacuumBackendAdapter(config, daq_factory=lambda board: daq)
            backend._safety_store = HardwareSafetyStore(store.path)
            return backend

        return store, daq, events, adapter

    def test_manual_mcc_off_without_a_queue_or_connection(self):
        store, _, events, adapter = self.manual_station()
        backend = adapter()
        with patch('rapid_main.diagnostic_services.VacuumController', side_effect=AssertionError('serial opened')):
            with self.assertRaises(HardwareSafetyError):
                backend.set_pump(True)
            self.assertEqual(events, [])
            record = backend.release_all_outputs()
        self.assertTrue(record.safe_state_confirmed)
        self.assertTrue(backend.output_state_known)
        self.assertFalse(backend.is_pump_on())
        self.assertEqual(events, [('write', 1, 6, False), ('read', 1, 6),
                                  ('write', 1, 5, False), ('read', 1, 5)])
        self.assertIsNone(store.pending())

    def test_manual_mcc_off_retries_interrupted_vacuum_stage_without_attestations(self):
        store, daq, events, adapter = self.manual_station()
        backend = adapter()
        profile = dict(helper='rapid_main_queue', resources={'vacuum': backend._binding()},
                       stage_profiles={'vacuum': backend.queue_station_binding()})
        session = QueueWorkflowSession.start(store, {}, profile)
        try:
            with session.claim() as child:
                token = child.begin('vacuum', {'action': 'enable'}, profile['stage_profiles']['vacuum'])
            with self.assertRaises(HardwareSafetyError):
                backend.release_all_outputs()
            self.assertEqual(events, [])
        finally:
            session.release()

        backend = adapter()
        self.assertTrue(backend.can_recover_pending)
        from rapid_main.app import MainWindow
        from rapid_main.device_ownership import DeviceOwnershipManager
        window = SimpleNamespace(_measurement_backend=SimpleNamespace(has_unresolved_hardware_fault=True),
                                 _vacuum_backend=backend, _ownership=DeviceOwnershipManager())
        MainWindow.acquire_device(window, 'vacuum', 'vacuum_panel').release()
        daq.stuck = 6
        with self.assertRaisesRegex(HardwareSafetyError, 'OFF remains unverified'):
            backend.release_all_outputs()
        self.assertFalse(backend.output_state_known)
        self.assertEqual(events[-2:], [('write', 1, 5, False), ('read', 1, 5)])
        self.assertEqual(store.pending()['stage']['status'], 'pending')
        self.assertEqual(store.pending()['manual_vacuum_off']['status'], 'pending')

        daq.stuck = None
        self.assertTrue(adapter().release_all_outputs().safe_state_confirmed)
        state = store.pending()
        self.assertEqual((state['stage']['token'], state['stage']['status']), (token, 'verified'))
        self.assertEqual(state['manual_vacuum_off']['status'], 'verified')
        self.assertEqual(store.verify_history(state), 1)
        self.assertTrue(all(event[3] is False for event in events if event[0] == 'write'))

    def test_manual_mcc_off_preserves_an_unrelated_pending_queue_stage(self):
        store, _, _, adapter = self.manual_station()
        backend = adapter()
        profile = dict(helper='rapid_main_queue', resources={'vacuum': backend._binding()},
                       stage_profiles={'vacuum': backend.queue_station_binding(), 'motion': {}})
        session = QueueWorkflowSession.start(store, {}, profile)
        try:
            with session.claim() as child:
                child.begin('motion', {'action': 'move'}, {})
            original_stage = store.pending()['stage']
        finally:
            session.release()
        self.assertTrue(backend.release_all_outputs().safe_state_confirmed)
        self.assertEqual(store.pending()['stage'], original_stage)
        self.assertEqual(store.pending()['manual_vacuum_off']['status'], 'verified')

    def test_station_bindings_and_no_serial_fallback(self):
        config = AppConfig()
        ini = Path(__file__).resolve().parents[3] / "VB6" / "settings" / "Paleomag_v3.INI"
        import_vb6_ini(config, ini)
        self.assertTrue(config.vacuum.enabled)
        self.assertEqual(config.vacuum.port, "")
        self.assertEqual(config.vacuum.mcc_outputs, {"pump": [0, 1, 5], "valve": [0, 1, 6]})
        config.vacuum.warn_threshold = 0  # Explicit command/readback-only acceptance.
        for port in ("", "COM5"):
            config.vacuum.port = port
            adapter = VacuumBackendAdapter(config.vacuum,
                daq_factory=lambda board: self.fail("Unexpected DAQ construction"))
            self.assertEqual(adapter.queue_station_binding()["port"], port)
            self.assertEqual(adapter.queue_station_binding()["mcc_outputs"], config.vacuum.mcc_outputs)
            self.assertFalse(adapter.is_connected())
            self.assertFalse(adapter.output_state_known)

    def test_mcc_queue_connect_reserves_outputs_without_io(self):
        config = VacuumConfig(port='', warn_threshold=0,
                              mcc_outputs={'pump': [0, 1, 5], 'valve': [0, 1, 6]})
        adapter = VacuumBackendAdapter(config, daq_factory=lambda board: self.fail('DAQ opened at connect'))
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'safety.json'
            adapter._safety_store = HardwareSafetyStore(path)
            store = QueueSafetyStore(path)
            profile = dict(helper='rapid_main_queue', resources={'vacuum': adapter._binding()},
                           stage_profiles={'vacuum': adapter.queue_station_binding()})
            session = QueueWorkflowSession.start(store, {}, profile)
            try:
                with session.claim(), patch('rapid_main.diagnostic_services.VacuumController',
                                            side_effect=AssertionError('vacuum serial opened')):
                    adapter.queue_connect(session)
                self.assertTrue(adapter.is_connected())
                self.assertTrue(adapter.outputs_held)
                self.assertFalse(adapter.output_state_known)
                self.assertIsNone(store.pending()['stage'])
            finally:
                session.release()

    def test_mcc_active_high_and_readback(self):
        events = []

        class Daq:
            board = 0
            readback = 0

            def digital_output(self, port, bit, high):
                events.append(("write", port, bit, high))

            def digital_input(self, port, bit):
                events.append(("read", port, bit))
                return self.readback

        daq = Daq()
        outputs = MccVacuumOutputs({"pump": [0, 1, 5], "valve": [0, 1, 6]},
                                   daq_factory=lambda board: daq)
        self.assertEqual(events, [])
        self.assertEqual(outputs.write("valve", False), {
            "transport": "mcc", "output": "valve", "board": 0, "port": 1, "bit": 6,
            "requested": 0, "readback": 0,
        })
        self.assertEqual(events, [("write", 1, 6, False), ("read", 1, 6)])
        with self.assertRaisesRegex(RuntimeError, "unverified"):
            outputs.write("pump", True)
        daq.readback = 1
        self.assertEqual(outputs.write("pump", True)["readback"], 1)

    def test_rejects_aliasing_pump_and_valve(self):
        with self.assertRaisesRegex(ValueError, "distinct"):
            MccVacuumOutputs({"pump": [0, 1, 5], "valve": [0, 1, 5]},
                             daq_factory=lambda board: self.fail("Unexpected DAQ construction"))

    def test_rejects_mismatched_board_before_writing(self):
        class Daq:
            board = 1

        outputs = MccVacuumOutputs({"pump": [0, 1, 5], "valve": [0, 1, 6]},
                                   daq_factory=lambda board: Daq())
        with self.assertRaisesRegex(RuntimeError, "original board 0"):
            outputs.write("valve", True)
