"""Borrow the native vacuum transport under a claimed durable queue owner."""
import copy
from dataclasses import dataclass, asdict, replace
from datetime import datetime, timezone
import json
import math
import uuid

from .twin.model import VacuumReading, ValueKind
from .twin.producers import emit, feed_for, pin_epoch

from rapidpy_common.hardware_safety import HardwareSafetyError
from rapidpy_common.queue_safety import QueueWorkflowSession
from rapidpy_common.vacuum_diagnostic_safety import (
    vacuum_binding, vacuum_output_evidence, vacuum_serial_acknowledged,
)


class MccQueueVacuumTransport:
    """Drive the VB6 digital lines after the optional serial command."""

    def __init__(self, outputs, serial_controller):
        self._outputs = outputs
        self._serial_controller = serial_controller
        self._port, self._baud = '', 9600
        self._connected = False
        self._motor_powered = self._valve_connected = None
        self._acknowledgements = []

    @property
    def mcc_bindings(self):
        return self._outputs.bindings

    @property
    def _serial(self):
        return self._serial_controller._serial if self._serial_controller is not None else None

    @property
    def is_connected(self):
        return self._connected and (self._serial_controller is None or self._serial_controller.is_connected)

    @property
    def is_enabled(self):
        return self._motor_powered is True and self._valve_connected is True

    @property
    def acknowledgements(self):
        return tuple(self._acknowledgements)

    def reset_acknowledgements(self):
        self._acknowledgements.clear()

    def connect(self, port, baudrate):
        self._port, self._baud = port, baudrate
        if self._serial_controller is not None:
            self._serial_controller.connect(port, baudrate=baudrate)
        self._connected = True

    def disconnect(self):
        if self._serial_controller is not None:
            self._serial_controller.disconnect()
        self._connected = False

    def _write(self, output, enabled, serial_method):
        if type(enabled) is not bool:
            raise HardwareSafetyError('Vacuum output requires an explicit boolean state.')
        state_attr = '_motor_powered' if output == 'pump' else '_valve_connected'
        setattr(self, state_attr, None)
        errors = []
        serial = self._serial_controller
        if serial is not None:
            serial.reset_acknowledgements()
            try:
                getattr(serial, serial_method)(enabled)
            except Exception as exc:
                errors.append(f'serial {output}: {exc}')
            replies = serial.acknowledgements
            self._acknowledgements.extend(replies)
            if not errors and (len(replies) != 1 or not vacuum_serial_acknowledged(output, enabled, replies[0])):
                errors.append(f'serial {output}: {"ON" if enabled else "OFF"} was not positively acknowledged.')
        if output in self.mcc_bindings and (not enabled or not errors):
            try:
                self._acknowledgements.append(self._outputs.write(output, enabled))
            except Exception as exc:
                errors.append(f'MCC {output}: {exc}')
        if errors:
            raise HardwareSafetyError('; '.join(errors))
        setattr(self, state_attr, enabled)

    def set_motor_power(self, enabled):
        self._write('pump', enabled, 'set_motor_power')

    def set_valve_connect(self, enabled):
        self._write('valve', enabled, 'set_valve_connect')

    def set_enabled(self, enabled):
        if enabled:
            self.set_motor_power(True)
            self.set_valve_connect(True)
        else:
            errors = []
            for action in (self.set_valve_connect, self.set_motor_power):
                try:
                    action(False)
                except Exception as exc:
                    errors.append(str(exc))
            if errors:
                raise HardwareSafetyError('; '.join(errors))


@dataclass(frozen=True)
class QueueVacuumRecord:
    operation: str
    station_binding: dict
    raw_acknowledgements: tuple
    hold_acknowledged: bool
    safe_state_confirmed: bool
    error: str = ''
    simulated: bool = False
    record_id: str = ''
    timestamp_iso: str = ''
    pump_enabled: bool = False
    valve_connected: bool = False
    output_state_acknowledged: bool = False

    def to_dict(self):
        snapshot = asdict(self)
        snapshot['schema'] = ('rapidpy.queue_vacuum_hold.v1' if self.operation == 'enable'
            else 'rapidpy.queue_vacuum_phase.v1' if self.operation == 'pump_ready'
            else 'rapidpy.queue_vacuum_release.v1')
        # Retain exact serial replies and MCC readbacks alongside the hold text.
        snapshot['command_evidence'] = list(snapshot['raw_acknowledgements'])
        snapshot['raw_acknowledgements'] = [
            f"MCC {item['output']}: {item['readback']}" if item.get('transport') == 'mcc'
            else f"{item['command']}: {item['reply']}"
            for item in self.raw_acknowledgements]
        return snapshot


def manual_vacuum_off(transport, profile):
    """Try both OFF commands even if serial connection or one output fails."""
    errors = []
    transport.reset_acknowledgements()
    try:
        try:
            if not transport.is_connected:
                transport.connect(profile['port'], profile['baud'])
        except Exception as exc:
            errors.append(f'Vacuum serial connection failed: {exc}')
        try:
            transport.set_enabled(False)
        except Exception as exc:
            errors.append(str(exc))
    finally:
        try:
            transport.disconnect()
        except Exception as exc:
            errors.append(f'Vacuum serial close failed: {exc}')
    evidence = transport.acknowledgements
    if not errors and not vacuum_output_evidence(profile, 'release', evidence, positive_off=True):
        errors.append('Both configured vacuum outputs require verified OFF evidence.')
    return QueueVacuumRecord('release', profile, evidence, False, not errors, '; '.join(errors),
        record_id=uuid.uuid4().hex, timestamp_iso=datetime.now(timezone.utc).isoformat(),
        output_state_acknowledged=not errors)


def queue_vacuum_binding(adapter):
    threshold = float(adapter._cfg.warn_threshold)
    if not math.isfinite(threshold) or threshold < 0:
        raise HardwareSafetyError('Queue vacuum acceptance threshold must be finite and nonnegative.')
    approval = None
    if adapter.pressure_telemetry_available is not True:
        approval = adapter._cfg.output_only_approval()
        if threshold > 0 and not approval:
            raise HardwareSafetyError('Queue vacuum requires pressure telemetry or dated output-only approval with both MCC readbacks.')
    binding = adapter._binding()
    mcc = adapter._mcc_outputs
    if binding.get('mcc_outputs', {}) != (
            {name: list(channel) for name, channel in mcc.bindings.items()} if mcc is not None else {}):
        raise HardwareSafetyError('Restore the original configured MCC vacuum bindings before I/O.')
    if approval:
        binding = dict(binding, output_only_approval=approval)
    return dict(binding, warn_threshold=threshold,
        pressure_telemetry=adapter.pressure_telemetry_available is True)


class QueueVacuumBinding:
    def __init__(self, adapter, session, *, twin_feed=None):
        self._twin_feed = twin_feed if twin_feed is not None else feed_for(adapter)
        self.adapter, self.session = adapter, session
        self.held = True  # An unqueried cached OFF value does not prove outputs off.
        self.error = ''
        self._connected_once = False
        self._recovery_required = False
        self.shutdown_release = None
        self._validate_owner()

    def set_twin_feed(self, feed):
        self._twin_feed = feed

    def _validate_owner(self):
        if not isinstance(self.session, QueueWorkflowSession):
            raise HardwareSafetyError('A durable native queue session is required.')
        self.session.child_store._owned()
        if self.session.store.path.resolve() != self.adapter._safety_store.path.resolve():
            raise HardwareSafetyError('Queue and vacuum must share the same fixed safety journal.')
        root = self.session.store._queue(self.session.token)
        expected = queue_vacuum_binding(self.adapter)
        if (root['profile'].get('helper') != 'rapid_main_queue'
                or root['profile']['stage_profiles'].get('vacuum') != expected
                or root['profile'].get('resources', {}).get('vacuum') != self.adapter._binding()):
            raise HardwareSafetyError('Restore the original queue vacuum port, baud, MCC wiring and acceptance binding before I/O.')
        self.profile = copy.deepcopy(expected)
        return root

    def connect(self, factory):
        self._validate_owner()
        if self.adapter._hold_session and self.adapter._hold_session.active:
            raise HardwareSafetyError('Release the diagnostic vacuum hold before starting a queue owner.')
        controller = self.adapter._pump_only_controller
        if controller is not None and controller.is_connected:
            self._validate_controller(controller)
            if self.session.is_recovery or not self._connected_once:
                self.adapter.output_state_known = False
            self._connected_once = True
            return
        if controller is not None:
            self._validate_controller(controller)
            controller.disconnect()  # Retain/retry any failed original handle close.
        if self._connected_once:
            self._recovery_required = True
        controller = factory()
        self.adapter._pump_only_controller = controller
        self.adapter.output_state_known = False
        try:
            controller.connect(self.profile['port'], baudrate=self.profile['baud'])
            if controller.is_connected is not True:
                raise HardwareSafetyError('Queue vacuum transport did not connect.')
            self._validate_controller(controller)
        except BaseException:
            try:
                controller.disconnect()
            except Exception:
                pass
            raise
        self.adapter._pump_only_controller = controller
        self.adapter.output_state_known = False
        self._connected_once = True

    def _validate_controller(self, controller):
        binding = self.adapter._binding()
        serial = controller._serial_controller if isinstance(controller, MccQueueVacuumTransport) else None
        if (vacuum_binding(controller) != binding
                or (isinstance(controller, MccQueueVacuumTransport)
                    and (controller._outputs is not self.adapter._mcc_outputs
                         or bool(binding['port']) != (serial is not None)
                         or serial is not None and vacuum_binding(serial) != {
                             'port': binding['port'], 'baud': binding['baud']}))):
            raise HardwareSafetyError('The actual vacuum transport differs from the original queue binding.')

    def set_outputs(self, *, pump_enabled, valve_connected, motors_stopped_verified=False,
                    specimen_secured=False, specimen_at_pickup_verified=False,
                    field_outputs_off_verified=False, transfer_pose=None):
        if type(pump_enabled) is not bool or type(valve_connected) is not bool:
            raise HardwareSafetyError('Queue pump and valve states must be explicit booleans.')
        if valve_connected and not pump_enabled:
            raise HardwareSafetyError('Queue grip requires the vacuum pump powered.')
        if transfer_pose is not None:
            from .queue_lift_transfer import QueueVacuumPoseProof
            from .queue_terminal import QueueTerminalPoseProof
            from .queue_startup import QueueEmptyRodStopProof
            if not isinstance(transfer_pose, (QueueVacuumPoseProof, QueueTerminalPoseProof, QueueEmptyRodStopProof)):
                raise HardwareSafetyError('Native original specimen pose proof is required.')
            transfer_pose.require(self.session, valve_connected)
            motors_stopped_verified = True
            specimen_at_pickup_verified = valve_connected
            specimen_secured = not valve_connected
        if valve_connected:
            from .queue_field_outputs import field_outputs_proof
            field_outputs_proof(self.session, field_outputs_off_verified)
        if valve_connected and not (motors_stopped_verified is True
                and specimen_at_pickup_verified is True):
            raise HardwareSafetyError('Verify motor stop, specimen pickup position and field outputs off before connecting grip.')
        return self._set_enabled(valve_connected, pump_ready=pump_enabled and not valve_connected,
            motors_stopped_verified=motors_stopped_verified, specimen_secured=specimen_secured,
            field_outputs_off_verified=field_outputs_off_verified, transfer_pose=transfer_pose)

    def set_enabled(self, enabled, *, motors_stopped_verified=False, specimen_secured=False,
                    field_outputs_off_verified=False):
        return self._set_enabled(enabled, motors_stopped_verified=motors_stopped_verified,
            specimen_secured=specimen_secured, field_outputs_off_verified=field_outputs_off_verified)

    @pin_epoch
    def _set_enabled(self, enabled, *, pump_ready=False, motors_stopped_verified=False,
                     specimen_secured=False, field_outputs_off_verified=False, transfer_pose=None):
        self._validate_owner()
        controller = self.adapter._require_controller()
        self._validate_controller(controller)
        if type(enabled) is not bool:
            raise HardwareSafetyError('Queue vacuum command must be an explicit boolean.')
        if (enabled or pump_ready) and (self.session.is_recovery or self._recovery_required):
            raise HardwareSafetyError('Queue restart recovery may release outputs but never replay vacuum enable.')
        field_proof = None
        if not enabled or field_outputs_off_verified is not False:
            from .queue_field_outputs import field_outputs_proof
            field_proof = field_outputs_proof(self.session, field_outputs_off_verified)
        if not enabled and not (motors_stopped_verified is True and specimen_secured is True):
            raise HardwareSafetyError('Verify motor stop, specimen support and field outputs off before queue vacuum release.')
        child = self.session.child_store
        pending = child.pending()
        if pending:
            if enabled or pump_ready or pending['family'] != 'vacuum' or pending['profile'] != self.profile:
                raise HardwareSafetyError('Recover the unfinished original queue stage before changing vacuum outputs.')
            token = pending['token']  # An explicit OFF request recovers; never replay ON.
        else:
            token = child.begin('vacuum', {'action': 'pump_ready' if pump_ready else 'enable' if enabled else 'release',
                                         'field_outputs_proof': field_proof,
                                         'transfer_pose': transfer_pose.record.to_dict() if transfer_pose else None}, self.profile)
        record, pressure = self._apply_outputs(controller, enabled, pump_ready=pump_ready)
        try:
            child.finish(token, self.profile, record)
        except Exception:
            self.error = 'Queue vacuum evidence could not be persisted; the original stage remains pending.'
            raise
        self._observe_outputs(record, pressure)
        if record.error:
            raise HardwareSafetyError('Queue vacuum state remains unverified: ' + record.error)
        self.held = enabled or pump_ready
        self.error = ''
        self.adapter.output_state_known = True
        return record

    @pin_epoch
    def release_for_shutdown(self, evidence):
        """OFF only, using the current shutdown readiness record in the original stage."""
        from .queue_restart import QueueContainmentRecord
        root = self._validate_owner()
        stage = root['stage']
        scope = 'restart' if self.session.is_recovery else 'live'
        if (not isinstance(evidence, QueueContainmentRecord) or evidence.scope != scope
                or not stage or stage['status'] != 'pending' or evidence.stage_token != stage['token']
                or evidence.status != 'release_ready' or evidence.shutdown_attestation is None
                or evidence.fields_off_verified is not True or evidence.motors_stopped_verified is not True
                or evidence.clearance_verified is not True
                or any(evidence.shutdown_attestation.get(key) is not True
                       for key in ('specimen_secured', 'empty_rod', 'work_area_clear'))
                or stage['record'] != json.loads(json.dumps(evidence.to_dict()))):
            raise HardwareSafetyError('Persist original shutdown support, clearance and cutoff evidence before release.')
        controller = self.adapter._require_controller()
        self._validate_controller(controller)
        self.shutdown_release = None
        result, pressure = self._apply_outputs(controller, False)
        if result.safe_state_confirmed and not vacuum_output_evidence(
                self.profile, 'release', result.raw_acknowledgements, positive_off=True):
            error = 'Valve or pump reply did not positively acknowledge OFF.'
            self.error = error
            result = replace(result, safe_state_confirmed=False, output_state_acknowledged=False, error=error)
        if result.safe_state_confirmed:
            self.shutdown_release = result
        self._observe_outputs(result, pressure)
        return result

    def _observe_outputs(self, record, pressure):
        emit(self, "result", lambda stamp: VacuumReading(
            stamp, connected=True, pump_on=record.pump_enabled if record.output_state_acknowledged else None,
            valve_connected=record.valve_connected if record.output_state_acknowledged else None,
            pressure_mtorr=pressure if pressure is not None and math.isfinite(pressure) and pressure >= 0 else None,
            pressure_telemetry_available=self.profile["pressure_telemetry"], fault=bool(record.error),
            detail=record.error or "Command acknowledged",
        ), kind=ValueKind.REQUESTED if record.output_state_acknowledged else ValueKind.OBSERVED)

    def _apply_outputs(self, controller, enabled, *, pump_ready=False):
        self.held = True
        self.adapter.output_state_known = False
        reset = getattr(controller, 'reset_acknowledgements', None)
        if not callable(reset):
            raise HardwareSafetyError('Native queue vacuum requires per-command acknowledgement evidence.')
        reset()
        error = ''
        pressure = None
        try:
            if pump_ready:
                controller.set_valve_connect(False)
                controller.set_motor_power(True)
            else:
                controller.set_enabled(enabled)
            action = 'pump_ready' if pump_ready else 'enable' if enabled else 'release'
            acknowledgements = controller.acknowledgements
            if not vacuum_output_evidence(self.profile, action, acknowledgements,
                                          positive_off=bool(self.profile.get('mcc_outputs'))):
                raise HardwareSafetyError('Queue vacuum lacks verified evidence for both outputs on the configured transports.')
            if enabled:
                if controller.is_enabled is not True:
                    raise HardwareSafetyError('Queue vacuum hold state is unverified.')
            elif controller._valve_connected is not False or controller._motor_powered is not pump_ready:
                raise HardwareSafetyError('The requested queue valve and pump states must both be acknowledged.')
            if enabled and self.profile['warn_threshold'] > 0 and not self.profile.get('output_only_approval'):
                pressure = float(self.adapter.read_pressure())
                if not math.isfinite(pressure) or pressure < 0 or pressure > self.profile['warn_threshold']:
                    raise HardwareSafetyError('Queue vacuum pressure is outside its original acceptance threshold.')
        except Exception as exc:
            error = str(exc) or type(exc).__name__
        record = QueueVacuumRecord('pump_ready' if pump_ready else 'enable' if enabled else 'release', copy.deepcopy(self.profile),
            tuple(copy.deepcopy(controller.acknowledgements)), enabled and not error,
            not enabled and not pump_ready and not error, error, record_id=uuid.uuid4().hex,
            timestamp_iso=datetime.now(timezone.utc).isoformat(), pump_enabled=enabled or pump_ready,
            valve_connected=enabled, output_state_acknowledged=not bool(error))
        if error:
            self.error = error
        return record, pressure

    def detach(self):
        self._validate_owner()
        controller = self.adapter._pump_only_controller
        if controller is None:
            raise HardwareSafetyError('The original queue vacuum transport handle is unavailable.')
        self._validate_controller(controller)
        root = self.session.store._queue(self.session.token)
        stage = root['stage']
        if (self.held or not self.adapter.output_state_known or child_pending(self.session)
                or not stage or stage['family'] != 'vacuum' or stage['status'] != 'verified'
                or stage['record'].get('schema') != 'rapidpy.queue_vacuum_release.v1'
                or stage['record'].get('safe_state_confirmed') is not True):
            raise HardwareSafetyError('Persist a verified original queue vacuum release before disconnecting its transport.')
        controller.disconnect()
        if controller.is_connected or controller._serial is not None:
            raise HardwareSafetyError('The original vacuum transport remains connected.')
        self.adapter.output_state_known = False


def child_pending(session):
    return session.child_store.pending() is not None
