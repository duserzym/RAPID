from pathlib import Path
root = Path('RapidPy/rapid_main/rapid_main')
shared = Path('RapidPy/rapidpy_common')
def edit(path, changes):
    data = path.read_bytes()
    newline = b'\r\n' if b'\r\n' in data else b'\n'
    text = data.decode('utf-8').replace('\r\n', '\n')
    for old, new in changes:
        if old not in text:
            raise ValueError((path, old))
        text = text.replace(old, new, 1)
    path.write_bytes(text.replace('\n', newline.decode()).encode('utf-8'))

p = root / 'diagnostic_services.py'
edit(p, [
('from .twin.model import (','from .twin.model import (\n    MoveMode,'),
('    pump_error = \'\'\n    try:', '''    pump_error = ''
    pressure_available = None

    def observed(**values):
        snapshot = VacuumSnapshot(**values)
        emit(backend, "snapshot", lambda stamp: VacuumReading(
            stamp, connected=snapshot.connected, pump_on=None if pump_error else snapshot.pump_on,
            pressure_mtorr=snapshot.pressure_mtorr, fault=snapshot.fault,
            detail=snapshot.fault_reason or snapshot.status, pressure_telemetry_available=pressure_available,
        ))
        return snapshot

    try:'''),
])
data=p.read_text(encoding='utf-8')
start=data.index('def read_vacuum_snapshot(')
end=data.index('def require_vacuum_ready(',start)
block=data[start:end].replace('return VacuumSnapshot(', 'return observed(').replace(
    '    if not pressure_telemetry_available:', '    pressure_available = pressure_telemetry_available\n    if not pressure_telemetry_available:')
edit(p, [(data[start:end],block)])
edit(p, [
('        self._state.pump_on = bool(on)\n','''        self._state.pump_on = bool(on)
        emit(self, "pump_status", lambda stamp: VacuumReading(stamp, connected=True, pump_on=self._state.pump_on))
'''),
('        return (float(x_emu), float(y_emu), float(z_emu))','''        moment = (float(x_emu), float(y_emu), float(z_emu))
        emit(self, "diagnostic_xyz", lambda stamp: SquidReading(stamp, role="diagnostic", moment_emu=moment))
        return moment'''),
('        return self.raw_client.read_xyz_raw()','''        raw = self.raw_client.read_xyz_raw()
        emit(self, "diagnostic_raw", lambda stamp: SquidReading(stamp, role="diagnostic raw", dvm_v=tuple(raw)))
        return raw'''),
('        self._status = "Susceptibility bridge zero confirmed."\n        return reply','''        self._status = "Susceptibility bridge zero confirmed."
        emit(self, "bridge_zero", lambda stamp: SusceptibilityReading(stamp, phase="bridge_zero", ok=True, detail=reply))
        return reply'''),
('        self._status = f"Susceptibility bridge reading: {value:.9g}"\n        return value','''        self._status = f"Susceptibility bridge reading: {value:.9g}"
        emit(self, "bridge_measure", lambda stamp: SusceptibilityReading(
            stamp, phase="bridge_measure", scaled_raw=value, reported_units="bridge scaled", ok=True,
        ))
        return value'''),
('        return (target, final, True)\n\n    def spin_turning','''        with scope(self, Channel[self._twin_axis(axis).name], "simulation_move", child=True) as operation_id:
            emit(self, "request", lambda stamp: MoveIntent(
                stamp, self._twin_axis(axis), operation_id, target_raw=target, command_raw=target,
                move_mode=MoveMode.ABSOLUTE, velocity_native=speed,
            ), kind=ValueKind.REQUESTED, operation_id=operation_id)
            emit(self, "stopped", lambda stamp: AxisSample(
                stamp, self._twin_axis(axis), final, MotionPhase.STOPPED, operation_id=operation_id,
            ), operation_id=operation_id)
        return (target, final, True)

    @staticmethod
    def _twin_axis(axis):
        return {"Changer (X)": Axis.X, "Changer (Y)": Axis.Y, "Turning": Axis.TURN, "Up/Down": Axis.LIFT}[axis]

    def spin_turning'''),
('        self._status = "AF field reset command issued."','        self._status = "AF field reset command issued."'),
('''            f"{command.sine_freq_hz:.3g} Hz, settle {command.settle_s:.3g} s."
        )
        return self._status''','''            f"{command.sine_freq_hz:.3g} Hz, settle {command.settle_s:.3g} s."
        )
        field = af_kind(command.calibrated_ramp.coil) if command.calibrated_ramp is not None else FieldKind.AF_AXIAL
        with scope(self, Channel[field.name], "simulation_af", child=True) as operation_id:
            field_event(self, "request", field, FieldPhase.REQUESTED, operation_id, kind=ValueKind.REQUESTED,
                        target_mT=command.field_mT)
        return self._status'''),
('''            f"{self._cfg.irm_steps} steps ({self._cfg.irm_ramp})."
        )
        return self._status''','''            f"{self._cfg.irm_steps} steps ({self._cfg.irm_ramp})."
        )
        with scope(self, Channel.IRM, "simulation_irm", child=True) as operation_id:
            field_event(self, "request", FieldKind.IRM, FieldPhase.REQUESTED, operation_id, kind=ValueKind.REQUESTED,
                        target_mT=self._cfg.irm_max_field, coil=self._cfg.irm_axis)
        return self._status'''),
('''            f"ARM requested: peak {self._cfg.arm_peak_af:.2f} mT, bias {self._cfg.arm_bias:.3f} mT."
        )
        return self._status''','''            f"ARM requested: peak {self._cfg.arm_peak_af:.2f} mT, bias {self._cfg.arm_bias:.3f} mT."
        )
        with scope(self, Channel.ARM_BIAS, "simulation_arm", child=True) as operation_id:
            field_event(self, "request", FieldKind.ARM_BIAS, FieldPhase.REQUESTED, operation_id,
                        kind=ValueKind.REQUESTED, bias_mT=self._cfg.arm_bias)
        with scope(self, Channel.AF_AXIAL, "simulation_arm_af", child=True) as operation_id:
            field_event(self, "request", FieldKind.AF_AXIAL, FieldPhase.REQUESTED, operation_id,
                        kind=ValueKind.REQUESTED, target_mT=self._cfg.arm_peak_af)
        return self._status'''),
('''        return bool(controller._motor_powered if self._queue_binding is not None else controller.is_enabled)''','''        powered = bool(controller._motor_powered if self._queue_binding is not None else controller.is_enabled)
        emit(self, "pump_status", lambda stamp: VacuumReading(
            stamp, connected=True, pump_on=powered, pressure_telemetry_available=False,
        ), kind=ValueKind.REQUESTED)
        return powered'''),
('''        return bool(controller._valve_connected if self._queue_binding is not None else controller.is_enabled)''','''        connected = bool(controller._valve_connected if self._queue_binding is not None else controller.is_enabled)
        emit(self, "valve_status", lambda stamp: VacuumReading(
            stamp, connected=True, valve_connected=connected, pressure_telemetry_available=False,
        ), kind=ValueKind.REQUESTED)
        return connected'''),
('''            except Exception:
                self.output_state_known = False
                raise
            finally:
                self._operation_active = False

    def recover_release''','''                emit(self, "outputs", lambda stamp: VacuumReading(
                    stamp, connected=True, pump_on=bool(on), valve_connected=bool(on),
                    pressure_telemetry_available=False, detail="Command acknowledged",
                ), kind=ValueKind.REQUESTED)
            except Exception as exc:
                self.output_state_known = False
                emit(self, "fault", lambda stamp: VacuumReading(stamp, fault=True, detail=str(exc)))
                raise
            finally:
                self._operation_active = False

    def recover_release'''),
('    def queue_station_binding(self):','''    def set_twin_feed(self, feed):
        super().set_twin_feed(feed)
        if self._queue_binding is not None:
            self._queue_binding._twin_feed = feed

    def queue_station_binding(self):'''),
('    def _observe_stopped(self, names, observations, phase):','''    def set_twin_feed(self, feed):
        super().set_twin_feed(feed)
        hook = getattr(self._client, "set_twin_observer", None)
        if hook is not None:
            hook(MotorFeedObserver(feed, chain=not self.use_xy_table) if feed is not None else None)

    def _observe_stopped(self, names, observations, phase):'''),
("            if failure:\n                errors.append(f'{name}: {failure}')\n        observations.append(dict(phase=phase, axes=stopped))",'''            if failure:
                errors.append(f'{name}: {failure}')
            observer = getattr(self._client, "_twin_observer", None)
            if observer is not None and samples:
                self._client._observe_twin("proof", self._axes[name], samples[-1]["position_raw"], not failure, phase)
        observations.append(dict(phase=phase, axes=stopped))'''),
('    def _slot_from_readbacks(self, readbacks):','    def _slot_from_readbacks(self, readbacks, *, observed=True):'),
("""            return geometry.slot_from_xy_counts(readbacks['Changer (X)'], readbacks['Changer (Y)'])
        return geometry.slot_from_counts(readbacks['Changer (X)'],
            alignment_offset=self._client.config.sample_hole_alignment_offset)""","""            slot = geometry.slot_from_xy_counts(readbacks['Changer (X)'], readbacks['Changer (Y)'])
        else:
            slot = geometry.slot_from_counts(readbacks['Changer (X)'],
                alignment_offset=self._client.config.sample_hole_alignment_offset)
        if observed:
            emit(self, "slot", lambda stamp: ChangerReading(stamp, observed_slot=slot))
        return slot"""),
("self._slot_from_readbacks({'Changer (X)': target})", "self._slot_from_readbacks({'Changer (X)': target}, observed=False)"),
("        return limits\n\n    def _legacy_hole_from_counts",'''        observer = getattr(self._client, "_twin_observer", None)
        if observer is not None:
            for name, switches in limits.items():
                self._client._observe_twin("limits", self._axes[name], switches, phase)
        return limits

    def _legacy_hole_from_counts'''),
('''        self._reference_connection_id = connection_id
        return result

    @_guard_dc_motor_motion
    def home_to_top''','''        self._reference_connection_id = connection_id
        emit(self, "reference_reset", lambda stamp: ChangerReading(stamp, observed_slot=result, reference_verified=True))
        return result

    @_guard_dc_motor_motion
    def home_to_top'''),
('''        self._reference_connection_id = connection_id
        return result

    def move_xy_to_corner''','''        self._reference_connection_id = connection_id
        emit(self, "reference_reset", lambda stamp: ChangerReading(stamp, reference_verified=True, transfer_phase="xy_home"))
        return result

    def move_xy_to_corner'''),
('''            if wait_for_stop:
                self._require_target(result)
            return result.target, result.final_position, result.success''','''            if wait_for_stop:
                try:
                    self._require_target(result)
                except Exception:
                    self._client._observe_twin("proof", axis_cfg, result.final_position, False, "target verification")
                    raise
            return result.target, result.final_position, result.success'''),
])
