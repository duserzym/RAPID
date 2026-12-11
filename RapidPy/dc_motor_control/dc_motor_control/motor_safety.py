"""Verified motion and recovery shared by the two standalone motor controls."""

from dataclasses import asdict, replace
from threading import Event

from PySide6 import QtCore

from rapidpy_common.hardware import MotorAxisConfig, MotorSerialClient
from rapidpy_common.hardware_safety import HardwareSafetyError, HardwareSafetyStore, default_safety_path
from rapidpy_common.motor_diagnostic_safety import finish_motor_axes, motor_axes_diagnostic_operation
from rapidpy_common.safety_ui import CloseoutGuard
from rapidpy_common.startup_closeout import APPS, CloseoutResult, SafeStateResult, SafetyLifecycle, describe_pending, owner_of


class MotorPorts:
    """Route the family stop verifier to each axis's physical transport."""

    def __init__(self, clients):
        self.clients = clients

    def _client(self, axis):
        client = self.clients.get(axis.port)
        if client is None or not client.is_connected:
            raise HardwareSafetyError(f"Motor port {axis.port} is unavailable.")
        return client

    def stop(self, axis):
        return self._client(axis).stop(axis)

    def halt(self, axis):
        return self._client(axis).halt(axis)

    def read_registers(self, axis, registers):
        return self._client(axis).read_registers(axis, registers)


class MotorSafety:
    BAUD = 57600

    def __init__(self, app_id, axes, *, store=None, client_factory=MotorSerialClient):
        self.app_id = app_id
        self.axes = axes
        self.store = store if store is not None else HardwareSafetyStore(default_safety_path())
        self.client_factory = client_factory
        self.bound = {}
        self.clients = {}
        self._unverified = set()
        self._recovery_clients = {}

    def _plan(self, action, names, **parameters):
        return dict(action=action, helper=self.app_id, owner_app=self.app_id,
                    recovery_panel=APPS[self.app_id][1], axes=list(names), parameters=parameters)

    def _profile(self, bindings):
        return dict(helper=self.app_id, baud=self.BAUD,
                    axes={name: asdict(axis) for name, axis in bindings.items()})

    @staticmethod
    def _validate_bindings(bindings):
        seen = set()
        for axis in bindings.values():
            binding = (axis.port, axis.address)
            if (not axis.port or axis.port.strip().upper() != axis.port
                    or type(axis.address) is not int or not 1 <= axis.address <= 254 or binding in seen):
                raise HardwareSafetyError(f"Check the original port and address for {axis.name}.")
            seen.add(binding)

    def _require_clear(self):
        status = describe_pending(self.app_id, self.store)
        if status.kind != "none":
            raise HardwareSafetyError(status.message)

    def status_for_display(self, result):
        if isinstance(result, Exception):
            detail = str(result).removeprefix("Outputs NOT verified off. ")
            pending = describe_pending(self.app_id, self.store)
            if pending.kind == "none":
                if detail.startswith("Another process is updating"):
                    return SafeStateResult(False, "busy", "Another process is using the instrument. Wait and try again.")
                return SafeStateResult(False, "error", detail)
            if pending.kind == "own":
                return SafeStateResult(False, "own", f"Motor stop could not be verified. {detail} Use Recover now.", True)
            return pending
        if not result.ok and result.kind == "held":
            pending = describe_pending(self.app_id, self.store)
            if pending.kind == "foreign":
                return pending
        if result.ok and result.message == "Outputs verified off.":
            return replace(result, message="Motor stop verified.")
        return result

    def connect(self, port, names, *, client=None):
        port = port.strip().upper()
        bindings = {name: replace(self.axes[name], port=port) for name in names}
        with self.store.operation_lease():
            self._require_clear()
            self._validate_bindings(self.bound | bindings)
            if any(name in self.bound and self.bound[name] != axis for name, axis in bindings.items()):
                raise HardwareSafetyError("Disconnect the original motor connection before changing its port.")
            connected = self.clients.get(port)
            if connected is None or not connected.is_connected:
                connected = connected or client or self.client_factory()
                try:
                    connected.connect(port, baudrate=self.BAUD)
                except Exception:
                    if not connected.is_connected:
                        raise
                    # A setup failure may leave an open handle that still needs verification.
                    self.clients[port] = connected
                    self.bound.update(bindings)
                    self._unverified.update(bindings)
                    raise
                self.clients[port] = connected
                self._unverified.update(bindings)
            self._unverified.update(bindings.keys() - self.bound.keys())
            self.bound.update(bindings)

    def run_motion(self, action, names, operation, cancel, **parameters):
        bindings = {name: self.bound[name] for name in names}
        clients = [self.clients[port] for port in dict.fromkeys(axis.port for axis in bindings.values())]
        if cancel.is_set():
            raise HardwareSafetyError("Motor command cancelled.")
        for client in clients:
            client._motion_cancel_check = cancel.is_set
        try:
            with motor_axes_diagnostic_operation(
                MotorPorts(self.clients), list(bindings.values()), self._plan(action, names, **parameters),
                self._profile(bindings), store=self.store,
            ):
                if cancel.is_set():
                    raise HardwareSafetyError("Motor command cancelled.")
                result = operation()
                if cancel.is_set():
                    raise HardwareSafetyError("Motor command cancelled.")
            return result
        finally:
            for client in clients:
                client._motion_cancel_check = None

    def _verify(self, names):
        if not names:
            return
        self._require_clear()
        bindings = {name: self.bound[name] for name in names}
        ready = {}
        try:
            with motor_axes_diagnostic_operation(
                MotorPorts(ready), list(bindings.values()), self._plan("verify_stopped", names),
                self._profile(bindings), store=self.store,
            ):
                self._open_stop_ports(bindings, ready)
            self._unverified.difference_update(names)
        finally:
            self._close_recovery_ports()

    def is_holding(self):
        return bool(self._unverified or self._recovery_clients)

    def release_held(self):
        status = describe_pending(self.app_id, self.store)
        if status.kind == "own":
            self.recover(status.state)
        elif status.kind != "none":
            raise HardwareSafetyError(status.message.removeprefix("Outputs NOT verified off. "))
        self._verify([name for name in self.bound if name in self._unverified])
        self._close_recovery_ports()

    def _close_recovery_ports(self):
        errors = []
        for port, client in list(self._recovery_clients.items()):
            try:
                client.disconnect()
            except Exception as exc:
                errors.append(f"{port}: {exc}")
            else:
                del self._recovery_clients[port]
        if errors:
            raise HardwareSafetyError("Motor connection could not be closed. " + ", ".join(errors))

    def _open_stop_ports(self, bindings, ready):
        for port in dict.fromkeys(axis.port for axis in bindings.values()):
            client = self.clients.get(port)
            if client is not None and client.is_connected:
                ready[port] = client
                continue
            client = self._recovery_clients.get(port)
            try:
                if client is None:
                    client = self.client_factory()
                    self._recovery_clients[port] = client
                if not client.is_connected:
                    client.open_for_stop(port, baudrate=self.BAUD)
                ready[port] = client
            except Exception:
                # An unavailable port must not prevent stops on the other ports.
                continue

    def recover(self, state):
        with self.store.operation_lease():
            current = self.store.pending()
            if (current is None or current["token"] != state["token"]
                    or current["family"] != "motion_diagnostic" or owner_of(current).app_id != self.app_id
                    or current["plan"].get("helper") != self.app_id):
                raise HardwareSafetyError("The unfinished motor operation changed. Check its owner and try again.")
            names = current["plan"].get("axes")
            saved = current["profile"].get("axes")
            if (not isinstance(names, list) or not names or not isinstance(saved, dict)
                    or any(not isinstance(name, str) or name not in self.axes for name in names)
                    or set(names) != saved.keys() or len(names) != len(saved)):
                raise HardwareSafetyError("The original motor axes could not be identified.")
            bindings = {}
            for name in names:
                entry = saved[name]
                port = entry.get("port") if isinstance(entry, dict) else None
                if not isinstance(port, str):
                    raise HardwareSafetyError("The original motor ports could not be identified.")
                bindings[name] = self.bound.get(name) or replace(self.axes[name], port=port)
            self._validate_bindings(self.bound | bindings)
            profile = self._profile(bindings)
            try:
                self.store.pending(profile)
            except HardwareSafetyError as exc:
                if not str(exc).startswith("Station wiring/calibration changed"):
                    raise
                raise HardwareSafetyError("Restore the original motor ports and addresses before recovery.") from exc
            try:
                ready = {}
                self._open_stop_ports(bindings, ready)
                finish_motor_axes(MotorPorts(ready), list(bindings.values()), self.store, current["token"],
                                  profile, current["plan"], [], recovery=True)
                self._unverified.difference_update(names)
            finally:
                self._close_recovery_ports()

    def disconnect(self, names):
        names = [name for name in names if name in self.bound]
        self._verify(names)
        self._disconnect_verified(names)

    def _disconnect_verified(self, names):
        if self._unverified.intersection(names):
            raise HardwareSafetyError("Verify the motors have stopped before disconnecting.")
        errors = []
        for name in names:
            port = self.bound[name].port
            if not any(other != name and axis.port == port for other, axis in self.bound.items()):
                try:
                    self.clients[port].disconnect()
                except Exception as exc:
                    errors.append(f"{port}: {exc}")
                    continue
                del self.clients[port]
            del self.bound[name]
        if errors:
            raise HardwareSafetyError("Motor connection could not be closed. " + ", ".join(errors))


class MotorLifecycle(SafetyLifecycle):
    def __init__(self, motors, *, stop_workers, shutdown=None):
        super().__init__(motors.app_id, store=motors.store, recover_own=motors.recover,
                         is_holding=motors.is_holding, release_held=motors.release_held, stop_workers=stop_workers)
        self._motors = motors
        self._shutdown = shutdown

    def disconnect(self, names):
        names = [name for name in names if name in self._motors.bound]
        self._motors._unverified.update(names)
        result = self.recover_now()
        if result.ok:
            self._motors._disconnect_verified(names)
        return result

    def closeout(self, *, workers_stopped=False):
        if not workers_stopped:
            waiting = self.stop_workers()
            if waiting is not None:
                return waiting
        names = list(self._motors.bound)
        self._motors._unverified.update(names)
        result = super().closeout(workers_stopped=True)
        if result.can_recover and describe_pending(self._motors.app_id, self._motors.store).kind == "foreign":
            return replace(result, can_recover=False)
        if result.can_close:
            try:
                self._motors._disconnect_verified(names)
                if self._shutdown is not None:
                    self._shutdown()
            except Exception as exc:
                message = str(exc).removeprefix("Outputs NOT verified off. ")
                return CloseoutResult(False, False, f"Outputs NOT verified off. {message}")
        return result


class MotorCloseoutGuard(CloseoutGuard):
    cancelled = QtCore.Signal(str)

    @property
    def closing(self):
        return self._closing

    @QtCore.Slot(object)
    def _closeout_finished(self, result):
        super()._closeout_finished(result)
        if not self._closing:
            self.cancelled.emit(self._banner.label.text())


class MotorCommandThread(QtCore.QThread):
    """Run a command until cancellation and verified cleanup have settled."""

    succeeded = QtCore.Signal(object)
    failed = QtCore.Signal(str)

    def __init__(self, operation, parent=None):
        super().__init__(parent)
        self._operation = operation
        self.cancel = Event()

    def run(self):
        try:
            self.succeeded.emit(self._operation(self.cancel))
        except Exception as exc:
            self.failed.emit(str(exc))
