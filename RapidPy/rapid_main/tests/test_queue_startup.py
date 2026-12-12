"""Original native startup with injected DLLs and serial transports only."""
import copy
import os
import unittest
from unittest.mock import patch

from rapid_main.af_thermal import AfThermalProtection
from rapid_main.diagnostic_services import VacuumBackendAdapter
from rapid_main.pulse_circuit import PulseCircuit
from rapid_main.queue_command_worker import QueueCommandWorker
from rapid_main.queue_restart import QueueRestartRecovery
from rapid_main.queue_startup import QueueNativeStartup
from rapidpy_common.adwin_af import AdwinBoardConfig
from rapidpy_common.hardware_safety import HardwareSafetyError
from rapidpy_common.queue_safety import QueueWorkflowSession
from rapidpy_common.relay_wiring import RelayWiring, save_relay_wiring
from tests import test_queue_backend_coordinator as backend_fixture
from tests.test_queue_vacuum import SerialInterface


class QueueStartupFixture(backend_fixture.QueueBackendCoordinatorFixture):
    def setUp(self):
        super().setUp()
        worker = self.command(self.backend.finish_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.session.release()
        self.vacuum_serial = SerialInterface({'10V00': 'CLOSED', '10MFF': 'ON',
                                             '10VFF': 'OPEN', '10M00': 'OFF'})
        self.addCleanup(lambda: self.vacuum._pump_only_controller.disconnect()
            if self.vacuum._pump_only_controller is not None else None)
        self.backend._config.vacuum = copy.deepcopy(self.vacuum._cfg)
        self.backend._config.irm_arm = copy.deepcopy(self.arm.cfg)
        self.backend._pulse_irm.make_circuit = lambda: PulseCircuit(self.backend._config.pulse_irm,
            self.daq, self.af, sleep=self.clock.sleep, monotonic=self.clock.monotonic)
        self.backend._queue_startup = None

    def use_mcc_vacuum(self, *, port=''):
        cfg = self.backend._config.vacuum
        cfg.port = port
        cfg.mcc_outputs = {'pump': [0, 1, 5], 'valve': [0, 1, 6]}
        writes, reads, levels = [], [], {}

        class Daq:
            board = 0

            def digital_output(self, port, bit, high):
                writes.append((port, bit, high))
                levels[port, bit] = int(high)

            def digital_input(self, port, bit):
                reads.append((port, bit))
                return levels[port, bit]

        daq = Daq()
        self.vacuum = VacuumBackendAdapter(cfg, daq_factory=lambda board: daq)
        self.vacuum._safety_store = self.store
        return daq, writes, reads

    def use_cooler(self, *, enabled=True):
        config = self.backend._config.af_demag
        config.cooler_enabled = enabled
        config.cooler_output = [0, 1, 2]
        events = []
        fixture = self

        class Daq:
            board = 0
            level = 0

            def digital_output(self, port, bit, high):
                phase = fixture.store.pending().get('cooler', {}).get('phase')
                events.append((phase, port, bit, high))
                self.level = int(high)

            def digital_input(self, port, bit):
                return self.level

        daq = Daq()
        self.backend._af_demag._thermal = AfThermalProtection(config, daq_factory=lambda board: daq)
        return daq, events

    def use_chain_station(self):
        from rapid_main.hardware_contracts import QueueHardwareBackend
        station = self.backend._config.motor_station
        station.use_xy_table = False
        station.hole_slot = 10
        station.controller['sample_hole_alignment_offset'] = -.02
        # Exercise production wiring construction, while retaining the fixture's
        # injected scientific and field circuits.
        with patch.object(QueueHardwareBackend, '_build_component', return_value=None):
            routed = QueueHardwareBackend(self.backend._config, safety_store=self.store)
        self.assertFalse(routed._backend_errors, routed._backend_errors)
        self.motor = self.backend._client = routed._client
        self.axes = self.backend._axes = routed._axes
        self.backend._motor_config = routed._motor_config
        self.backend._direction_up = True
        self.addCleanup(self.motor.disconnect)

    def prepare(self, *, plan=None, **kwargs):
        arguments = dict(run_id='new-run', operator='Operator', empty_rod_confirmed=True)
        arguments.update(kwargs)
        original = plan if plan is not None else {
            'commands': [{'command_type': 'Meas', 'measurement_labels': ['AF50']}], 'samples': ['S1'],
        }
        startup = self.backend.prepare_queue_lifetime(self.vacuum, original, **arguments)
        self.addCleanup(startup.session.release)
        self.session = startup.session
        # Use deterministic clocks for native verification; commands remain real
        # adapter calls against the injected serial/DLL interfaces.
        startup.table.sleep = self.clock.sleep
        return startup

    def arm_xy_edges(self):
        native = self.motor.connect
        def connect(*args, **kwargs):
            native(*args, **kwargs)
            for key, negative, positive in (('changer_x', 4, 5), ('changer_y', 5, 6)):
                serial = self.motor._connections[self.axes[key].port]._serial
                serial.status = (1 << negative) | (1 << positive)
                def observe(command, serial=serial, neg=negative, pos=positive):
                    if command.startswith('135 '):
                        distance = int(command.split()[1])
                        serial.position = -1000 if distance < 0 else 1000
                        serial.status = (1 << pos) if distance < 0 else (1 << neg)
                serial.on_write = observe
        return patch.object(self.motor, 'connect', side_effect=connect)

class QueueStartupTests(QueueStartupFixture, unittest.TestCase):
    def test_missing_acquisition_geometry_blocks_before_new_root_or_io(self):
        config = self.backend._config
        before = self.store.read(), len(self.commands), len(self.vacuum_serial.writes)
        with patch.object(config.motion, 'zero_pos', 0):
            with self.assertRaisesRegex(HardwareSafetyError, 'lift positions'):
                self.prepare()
        station = config.motor_station
        del station.xy_positions[str(station.hole_slot)]
        with self.assertRaisesRegex(ValueError, 'coordinate pair'):
            self.prepare()
        self.assertEqual((self.store.read(), len(self.commands), len(self.vacuum_serial.writes)), before)

    def test_retained_squid_handle_blocks_preparation_before_new_root_or_io(self):
        raw = self.backend._measurement.prepare_raw_client()
        raw._serial = object()
        before = self.store.read(), len(self.commands), len(self.vacuum_serial.writes)
        try:
            with self.assertRaisesRegex(HardwareSafetyError, 'retained SQUID'):
                self.prepare()
            self.assertEqual((self.store.read(), len(self.commands), len(self.vacuum_serial.writes)), before)
        finally:
            raw._serial = None

    def test_squid_motor_port_alias_blocks_before_new_root_or_io(self):
        self.backend._config.squid.port = chr(92) * 2 + '.' + chr(92) + 'com3'
        before = self.store.read(), len(self.commands)
        with self.assertRaisesRegex(HardwareSafetyError, 'distinct serial circuits'):
            self.prepare()
        self.assertEqual((self.store.read(), len(self.commands)), before)

    def test_vacuum_motor_port_collision_blocks_before_new_root_or_io(self):
        self.backend._config.vacuum.port = self.vacuum._cfg.port = 'COM3'
        before = self.store.read(), len(self.commands)
        with self.assertRaisesRegex(HardwareSafetyError, 'distinct serial circuits'):
            self.prepare()
        self.assertEqual((self.store.read(), len(self.commands)), before)

    def test_prepare_records_empty_rod_and_all_profiles_without_any_io(self):
        before = len(self.commands), len(self.vacuum_serial.writes)
        startup = self.prepare()
        state = startup.session.store.read()
        self.assertEqual((len(self.commands), len(self.vacuum_serial.writes)), before)
        self.assertEqual(state['stage_count'], 0)
        self.assertEqual(state['plan']['startup']['operator'], 'Operator')
        self.assertTrue(state['plan']['startup']['empty_rod_confirmed'])
        self.assertEqual(set(state['profile']['stage_profiles']),
            {'motion', 'vacuum', 'field_outputs', 'acquisition', 'af', 'arm', 'pulse', 'rrm'})
        self.assertIs(self.backend._safety_store, startup.session.child_store)

    def test_prepare_refreshes_confirmed_wiring_and_queue_recovery_requires_the_same_file(self):
        self.enterContext(patch.dict(os.environ, RAPID_STATION_DATA_DIR=str(self.store.path.parent)))
        self.af.board = AdwinBoardConfig.for_station()
        wiring = RelayWiring(("af_common", "axial", "transverse", "irm", "unused", "unused")).confirmed_in_tester()
        save_relay_wiring(wiring)
        before = list(self.commands)
        startup = self.prepare()
        profile = startup.session.store.read()["profile"]
        self.assertEqual(profile["stage_profiles"]["pulse"]["relay_wiring"], wiring.to_dict())
        self.assertEqual(self.commands, before)
        save_relay_wiring(RelayWiring().confirmed_in_tester())
        with self.assertRaisesRegex(HardwareSafetyError, r"relay_wiring.json.*Saved roles:.*bit 3=irm.*Current roles:.*bit 3=unused.*RAPID main") as caught:
            startup.session.store.pending(profile)
        self.assertNotIn("reboot", str(caught.exception))

    def test_restart_verifies_cooler_off_for_a_legacy_pending_treatment(self):
        daq, events = self.use_cooler()
        _, _, _, profile = QueueNativeStartup.station_bindings(self.backend, self.vacuum)
        del profile['resources']['af_cooler']
        for family in ('af', 'arm', 'pulse', 'rrm'):
            profile['stage_profiles'][family]['af_demag']['temperature_max_wait_s'] = (
                self.backend._config.af_demag.temperature_max_wait_s)
        session = QueueWorkflowSession.start(self.store, {}, profile, run_id='legacy-run')
        with session.claim() as child:
            token = child.begin('af', {}, profile['stage_profiles']['af'], sample_id='S1')
        session.release()
        daq.level = 1

        original = self.store.pending()
        recovery = QueueRestartRecovery(self.backend, self.vacuum, original, operator='Operator')
        try:
            with patch.object(daq, 'digital_input', return_value=1):
                with self.assertRaisesRegex(HardwareSafetyError, 'cooler OFF'):
                    recovery.run()
        finally:
            recovery.release()

        pending = self.store.pending()
        self.assertEqual(pending['stage']['token'], token)
        self.assertEqual(pending['stage']['status'], 'pending')
        recovery = QueueRestartRecovery(self.backend, self.vacuum, pending, operator='Operator')
        try:
            recovery.run()
        finally:
            recovery.release()
        self.assertEqual(self.store.pending()['stage']['record']['status'], 'contained')
        self.assertEqual(events, [(None, 1, 2, False), (None, 1, 2, False)])

    def test_native_startup_then_terminal_settlement_uses_original_worker_claim(self):
        startup = self.prepare()
        with self.arm_xy_edges():
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.assertTrue(startup.completed)
        self.assertIs(self.backend._queue_coordinator.session, startup.session)
        self.assertTrue(self.vacuum.is_pump_on())
        self.assertFalse(self.vacuum.is_valve_connected())
        with startup.session.claim():
            self.assertEqual(self.backend._queue_coordinator.reference.require(startup.session).phase, 'referenced')
        worker = self.command(self.backend.finish_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.assertIsNone(startup.session.store.pending())
        self.assertIsNone(self.backend._queue_startup)
        self.assertIsNotNone(startup.session._lease)

    def test_mcc_only_startup_and_terminal_without_vacuum_serial(self):
        _, writes, reads = self.use_mcc_vacuum()
        startup = self.prepare()
        self.assertEqual(writes, [])
        with self.arm_xy_edges(), patch('rapid_main.diagnostic_services.VacuumController',
                                       side_effect=AssertionError('vacuum serial opened')):
            worker = self.command(self.backend.start_queue_lifetime)
            self.assertTrue(worker.ok, worker.error)
            self.assertTrue(self.vacuum.is_pump_on())
            self.assertFalse(self.vacuum.is_valve_connected())
            worker = self.command(self.backend.finish_queue_lifetime)
            self.assertTrue(worker.ok, worker.error)
        self.assertEqual(writes, [(1, 6, False), (1, 5, True), (1, 6, False), (1, 5, False)])
        self.assertEqual(reads, [(port, bit) for port, bit, _ in writes])
        self.assertFalse(self.vacuum.is_connected())
        self.assertIsNone(self.store.pending())
        self.assertGreater(self.store.verify_history(self.store.read()), 0)

    def test_dual_vacuum_writes_serial_before_each_mcc_bit(self):
        daq, _, _ = self.use_mcc_vacuum(port='COM11')
        startup = self.prepare()
        events = []
        serial_write, daq_write = self.vacuum_serial.write, daq.digital_output

        def observe_serial(payload):
            if payload != b'\r':
                events.append(payload.decode())
            return serial_write(payload)

        def observe_bit(port, bit, high):
            stage = self.store.pending()['stage']
            self.assertEqual((stage['family'], stage['status']), ('vacuum', 'pending'))
            events.append((bit, high))
            daq_write(port, bit, high)

        with (self.arm_xy_edges(), patch.object(self.vacuum_serial, 'write', observe_serial),
              patch.object(daq, 'digital_output', observe_bit)):
            worker = self.command(self.backend.start_queue_lifetime)
            self.assertTrue(worker.ok, worker.error)
            worker = self.command(self.backend.finish_queue_lifetime)
            self.assertTrue(worker.ok, worker.error)
        self.assertEqual(events, ['C', '10V00', (6, False), 'E', '10MFF', (5, True),
                                  'C', '10V00', (6, False), 'D', '10M00', (5, False)])
        release = self.store.read()['stage']['plan']['vacuum_release']
        self.assertEqual([entry.get('transport', 'serial') for entry in release['command_evidence']],
                         ['serial', 'mcc', 'serial', 'mcc'])
        self.assertIsNone(startup.session.store.pending())

    def test_dual_vacuum_requires_serial_valve_off_before_pump_enable(self):
        _, writes, _ = self.use_mcc_vacuum(port='COM11')
        self.vacuum_serial._responses['10V00'] = 'ERR'
        self.prepare()
        worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('serial valve', worker.error)
        self.assertEqual(writes, [(1, 6, False)])
        self.assertNotIn(b'10MFF', self.vacuum_serial.writes)
        self.assertTrue(self.vacuum.outputs_held)
        self.assertFalse(self.vacuum.output_state_known)
        self.assertEqual(self.store.pending()['stage']['status'], 'pending')

    def test_dual_vacuum_skips_mcc_pump_on_after_serial_on_failure(self):
        _, writes, _ = self.use_mcc_vacuum(port='COM11')
        self.vacuum_serial._responses['10MFF'] = 'ERR'
        self.prepare()
        worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('serial pump', worker.error)
        self.assertEqual(writes, [(1, 6, False)])
        self.assertIn(b'10MFF', self.vacuum_serial.writes)
        controller = self.vacuum._pump_only_controller
        self.assertIsNone(controller._motor_powered)
        self.assertIs(controller._valve_connected, False)
        self.assertFalse(self.vacuum.output_state_known)
        self.assertEqual(self.store.pending()['stage']['status'], 'pending')

    def test_enabled_cooler_stays_on_across_ramp_contexts_until_terminal(self):
        _, events = self.use_cooler()
        startup = self.prepare()
        self.assertEqual(events, [])
        self.assertEqual(self.store.pending()['cooler']['phase'], 'idle')
        with self.arm_xy_edges():
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.assertEqual(self.store.pending()['cooler']['on_readback'], 1)
        with startup.session.claim():
            for _ in range(2):
                startup.cooler.require_on()
                with startup.cooler.thermal.cooling():
                    self.assertTrue(startup.cooler.thermal.cooler_active)
        self.assertEqual(events, [('enable_pending', 1, 2, True)])
        worker = self.command(self.backend.finish_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.assertEqual(events, [('enable_pending', 1, 2, True), ('off_pending', 1, 2, False)])
        self.assertEqual(self.store.read()['cooler']['off_readback'], 0)
        self.assertFalse(startup.cooler.thermal.cooler_run_owned)

    def test_disabled_cooler_does_not_touch_imported_bit(self):
        _, events = self.use_cooler(enabled=False)
        self.prepare()
        with self.arm_xy_edges():
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        worker = self.command(self.backend.finish_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.assertEqual(events, [])
        self.assertNotIn('cooler', self.store.read())

    def test_run_without_af_leaves_enabled_cooler_idle(self):
        _, events = self.use_cooler()
        self.prepare(plan={'commands': [{'command_type': 'Meas', 'measurement_labels': ['NRM', 'IRM10']}]})
        with self.arm_xy_edges():
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        worker = self.command(self.backend.finish_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        self.assertEqual(events, [])
        self.assertEqual(self.store.read()['cooler']['phase'], 'idle')

    def test_failed_cooler_on_readback_attempts_verified_off(self):
        daq, events = self.use_cooler()
        self.prepare()
        with self.arm_xy_edges(), patch.object(daq, 'digital_input', return_value=0):
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('unverified', worker.error)
        self.assertEqual(events, [('enable_pending', 1, 2, True), ('off_pending', 1, 2, False)])
        self.assertEqual(self.store.pending()['cooler']['off_readback'], 0)

    def test_cancelled_worker_stops_cooler_and_keeps_queue_pending(self):
        _, events = self.use_cooler()
        startup = self.prepare()
        with self.arm_xy_edges():
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertTrue(worker.ok, worker.error)
        worker = QueueCommandWorker(self.backend, lambda: self.fail('cancelled action ran'))
        worker.stop()
        worker.run()
        self.assertIn('cancelled', worker.error)
        self.assertIn('OFF for the rest of this run', worker.error)
        self.assertEqual(events[-1], ('off_pending', 1, 2, False))
        self.assertEqual(self.store.pending()['cooler']['off_readback'], 0)
        with startup.session.claim(), self.assertRaisesRegex(HardwareSafetyError, 'must verify ON'):
            startup.cooler.require_on()

    def test_missing_confirmation_or_named_operator_never_begins_or_actuates(self):
        before = self.store.read(), len(self.commands), len(self.vacuum_serial.writes)
        for kwargs in ({'empty_rod_confirmed': False}, {'empty_rod_confirmed': 1}, {'operator': ''}):
            with self.assertRaises(HardwareSafetyError):
                self.prepare(**kwargs)
        self.assertEqual((self.store.read(), len(self.commands), len(self.vacuum_serial.writes)), before)

    def test_field_cutoff_failure_never_opens_motor_or_vacuum_ports(self):
        startup = self.prepare()
        self.cap_voltage = .5
        with patch.object(self.motor, 'connect') as motor_connect, patch.object(self.vacuum, 'queue_connect') as vacuum_connect:
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        motor_connect.assert_not_called()
        vacuum_connect.assert_not_called()
        self.assertEqual(startup.session.store.pending()['stage']['family'], 'field_outputs')
        retry = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(retry.ok)
        self.assertIn('cannot replay', retry.error)

    def test_motion_stage_precedes_motor_connection_and_broadcast(self):
        startup = self.prepare()
        native = self.motor.connect
        def observe(*args, **kwargs):
            state = startup.session.store.pending()
            self.assertEqual(state['stage']['status'], 'pending')
            self.assertEqual(state['stage']['plan']['action'], 'connect_empty_station_and_verify_stop')
            return native(*args, **kwargs)
        with patch.object(self.motor, 'connect', side_effect=observe), patch.object(self.vacuum, 'queue_connect', side_effect=RuntimeError('boundary reached')):
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('boundary reached', worker.error)
        self.assertEqual(startup.session.store.pending()['stage']['record']['schema'], 'rapidpy.queue_startup_stop.v1')

    def test_failed_stop_never_connects_vacuum_or_homes(self):
        startup = self.prepare()
        with patch.object(startup.table, '_stopped', return_value=({}, 'moving readback')), patch.object(self.vacuum, 'queue_connect') as connect:
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('moving readback', worker.error)
        connect.assert_not_called()
        self.assertEqual(startup.session.store.pending()['stage']['status'], 'pending')

    def test_changed_prepared_configuration_fails_before_field_or_connection_io(self):
        self.prepare()
        self.backend._config.squid.samples_per_pos += 1
        before = len(self.commands)
        worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertEqual(len(self.commands), before)
        self.assertIn('bindings changed', worker.error)

    def test_unclaimed_startup_cannot_issue_commands(self):
        startup = self.prepare()
        before = len(self.commands)
        with self.assertRaises(HardwareSafetyError): startup.run()
        self.assertEqual(len(self.commands), before)

    def test_changed_original_motor_calibration_cannot_prepare_a_new_owner(self):
        self.backend._config.motor_station.controller['changer_speed'] += 1
        before = self.store.read(), len(self.commands)
        with self.assertRaisesRegex(HardwareSafetyError, 'accepted native'):
            self.prepare()
        self.assertEqual((self.store.read(), len(self.commands)), before)

    def test_retained_motor_handle_cannot_be_replaced_by_startup(self):
        self.motor.connect()
        handles = dict(self.motor._connections)
        with self.assertRaisesRegex(HardwareSafetyError, 'retained motor'):
            self.prepare()
        self.assertEqual(self.motor._connections, handles)

    def test_precancelled_startup_worker_leaves_root_pending_without_io(self):
        startup = self.prepare()
        before = len(self.commands), len(self.vacuum_serial.writes)
        worker = QueueCommandWorker(self.backend, self.backend.start_queue_lifetime, recover_on_error=False)
        worker.stop()
        worker.run()
        self.assertFalse(worker.ok)
        self.assertEqual((len(self.commands), len(self.vacuum_serial.writes)), before)
        self.assertEqual(startup.session.store.pending()['stage_count'], 0)

    def test_failed_empty_lift_top_never_zeroes_or_references_xy(self):
        startup = self.prepare()
        native = self.motor.connect
        def connect(*args, **kwargs):
            native(*args, **kwargs)
            serial = self.motor._connections['COM5']._serial
            serial.status = 0
            serial.on_write = lambda command: setattr(serial, 'status', 0)
        with patch.object(self.motor, 'connect', side_effect=connect), patch.object(self.motor, 'zero_target_pos') as zero:
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('top switch', worker.error)
        zero.assert_not_called()
        self.assertEqual(startup.session.store.pending()['stage']['status'], 'pending')
        self.assertTrue(self.vacuum.is_pump_on())
        self.assertFalse(self.vacuum.is_valve_connected())

    def test_empty_lift_from_below_top_uses_one_switch_guarded_sweep_before_zero(self):
        startup = self.prepare()
        native_connect, native_move = self.motor.connect, self.motor.move_motor
        moves = []
        def connect(*args, **kwargs):
            native_connect(*args, **kwargs)
            serial = self.motor._connections['COM5']._serial
            serial.status, serial.position = 0, -2000
        def move(axis, target, speed, **kwargs):
            moves.append((axis.name, target, kwargs))
            state = startup.session.store.pending()
            self.assertEqual(state['stage']['plan']['action'], 'reference_confirmed_empty_lift')
            self.assertEqual(state['stage']['status'], 'pending')
            return native_move(axis, target, speed, **kwargs)
        with patch.object(self.motor, 'connect', side_effect=connect), patch.object(self.motor, 'move_motor', side_effect=move), patch('rapid_main.queue_startup.QueueXYReference.home', side_effect=RuntimeError('XY boundary')):
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('XY boundary', worker.error)
        self.assertEqual(len(moves), 1)
        self.assertEqual(moves[0][1], 195000)
        self.assertEqual((moves[0][2]['stop_enable'], moves[0][2]['stop_condition']), (-1, 1))
        self.assertEqual(self.motor._connections['COM5']._serial.position, 0)
        self.assertEqual(startup.session.store.pending()['stage']['record']['schema'], 'rapidpy.queue_empty_lift_reference.v1')

    def test_cancel_after_empty_lift_sweep_stops_without_zero_or_xy_motion(self):
        startup = self.prepare()
        native_connect, native_move = self.motor.connect, self.motor.move_motor
        cancelled = False
        startup.table.should_cancel = lambda: cancelled
        def connect(*args, **kwargs):
            native_connect(*args, **kwargs)
            self.motor._connections['COM5']._serial.status = 0
        def move(*args, **kwargs):
            nonlocal cancelled
            result = native_move(*args, **kwargs)
            cancelled = True
            return result
        with patch.object(self.motor, 'connect', side_effect=connect), patch.object(self.motor, 'move_motor', side_effect=move), patch.object(self.motor, 'zero_target_pos') as zero:
            worker = self.command(self.backend.start_queue_lifetime)
        self.assertFalse(worker.ok)
        self.assertIn('cancelled', worker.error)
        zero.assert_not_called()
        self.assertEqual(startup.session.store.pending()['stage']['status'], 'pending')
        self.assertFalse(self.vacuum.is_valve_connected())
