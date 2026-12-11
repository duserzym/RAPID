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

p = root / 'pulse_circuit.py'
p_text = p.read_text(encoding='utf-8')
anchor = 'import uuid\n' if 'import uuid\n' in p_text else 'from __future__ import annotations\n'
edit(p, [
(anchor, anchor+'\nfrom .twin.model import Channel, FieldKind, FieldPhase, ValueKind\nfrom .twin.producers import field_event, scope\n'),
('monotonic=time.monotonic,clock=None):','monotonic=time.monotonic,clock=None, twin_feed=None):\n        self._twin_feed = twin_feed'),
('''        """Zero/bleed only: never charge or assert the active-low fire switch."""
''','''        """Zero/bleed only: never charge or assert the active-low fire switch."""
        with scope(self, Channel.IRM, "pulse_recovery", child=True) as operation_id:
            field_event(self, "start", FieldKind.IRM, FieldPhase.DISCHARGE, operation_id, sample_id=sample_id)
            return self._recover(sample_id, run_id, clear_relays, operation_id)

    def _recover(self, sample_id, run_id, clear_relays, operation_id):
'''),
('        if errors:\n            raise PulseCircuitError(record)','        self._observe_circuit_result(record, operation_id)\n        if errors:\n            raise PulseCircuitError(record)'),
('    def execute(self,plan,*,sample_id,run_id,position_for_pulse=None):\n        phases,readings,cleanup = [],[],[]','''    def execute(self,plan,*,sample_id,run_id,position_for_pulse=None):
        with scope(self, Channel.IRM, "pulse", child=True) as operation_id:
            return self._execute(plan, sample_id, run_id, position_for_pulse, operation_id)

    def _execute(self, plan, sample_id, run_id, position_for_pulse, operation_id):
        phases,readings,cleanup = [],[],[]
        field_event(self, "request", FieldKind.IRM, FieldPhase.REQUESTED, operation_id, kind=ValueKind.REQUESTED,
                    sample_id=sample_id, target_mT=plan.field_mT, coil=plan.coil)
        def observe(name, phase, **details):
            field_event(self, name, FieldKind.IRM, phase, operation_id, sample_id=sample_id,
                        target_mT=plan.field_mT, coil=plan.coil, **details)'''),
('''                phases.append(PulsePhase(name,self.clock().isoformat(),True,str(value)))
                return value
            except Exception as exc:
                phases.append(PulsePhase(name,self.clock().isoformat(),False,str(exc)))
                raise
        def cancel():''','''                phases.append(PulsePhase(name,self.clock().isoformat(),True,str(value)))
                if operation_id is not None:
                    if name in ("charge_readback", "pre_fire_readback", "discharge_readback"):
                        phase_kind = FieldPhase.DISCHARGE if name == "discharge_readback" else FieldPhase.CHARGE
                        observe(f"{name}:{len(phases)}", phase_kind, capacitor_v=value, detail=name)
                    elif name == "fire_on" or (name.startswith("residual_fire_") and not name.startswith("residual_fire_off")):
                        observe(f"phase_exit:{name}", FieldPhase.FIRE, at_load=name != "fire_on",
                                capacitor_v=readings[-1] if readings else None, detail=name)
                return value
            except Exception as exc:
                phases.append(PulsePhase(name,self.clock().isoformat(),False,str(exc)))
                observe(f"phase_exit:{name}:{len(phases)}", FieldPhase.FAULT, ok=False, detail=str(exc))
                raise
        def cancel():'''),
('''                if temperature>=self.cfg.temperature_hot_c:''','''                if operation_id is not None:
                    observe(f"temperature:{len(phases)}:{channel}", FieldPhase.CHARGE,
                            temperature_c=(temperature,), detail=f"Temperature channel {channel}")
                if temperature>=self.cfg.temperature_hot_c:'''),
('        if error or cleanup:\n            raise PulseCircuitError(record)\n        return record','''        self._observe_circuit_result(record, operation_id)
        if error or cleanup:
            raise PulseCircuitError(record)
        return record

    def _observe_circuit_result(self, record, operation_id):
        failed = bool(record.error or record.cleanup_errors)
        field_event(self, "fault" if failed else "off", FieldKind.IRM, FieldPhase.FAULT if failed else FieldPhase.OFF,
                    operation_id, sample_id=record.sample_id, ok=not failed,
                    output_off_verified=record.safe_state_confirmed,
                    capacitor_v=record.capacitor_readings_v[-1] if record.capacitor_readings_v else None,
                    detail=record.error or "; ".join(record.cleanup_errors))'''),
])
p = root / 'arm_bias.py'
edit(p, [
('from __future__ import annotations\n','''from __future__ import annotations

from .twin.model import Channel, FieldKind, FieldPhase, ValueKind
from .twin.producers import field_event, scope
'''),
('def __init__(self, cfg, *, controller=None):','def __init__(self, cfg, *, controller=None, twin_feed=None):\n        self._twin_feed = twin_feed'),
('        voltage = plan_arm_bias(bias_mT, self.cfg)\n        try:', '''        voltage = plan_arm_bias(bias_mT, self.cfg)
        with scope(self, Channel.ARM_BIAS, "bias") as operation_id:
            field_event(self, "request", FieldKind.ARM_BIAS, FieldPhase.REQUESTED, operation_id,
                        kind=ValueKind.REQUESTED, bias_mT=bias_mT)
            return self._apply_bias(voltage, bias_mT, operation_id)

    def _apply_bias(self, voltage, bias_mT, operation_id):
        try:'''),
('            self._set_bias_voltage(voltage)\n        except Exception as exc:','''            self._set_bias_voltage(voltage)
        except Exception as exc:
            field_event(self, "fault", FieldKind.ARM_BIAS, FieldPhase.FAULT, operation_id,
                        ok=False, detail=str(exc))'''),
('            raise\n\n    def _set_bias_voltage', '''            raise
        field_event(self, "result", FieldKind.ARM_BIAS, FieldPhase.HOLD if voltage > 0 else FieldPhase.RESET,
                    operation_id, kind=ValueKind.REQUESTED, bias_mT=bias_mT, ok=True,
                    detail="Bias writes acknowledged")

    def _set_bias_voltage'''),
('    def clear_bias(self):\n        errors = []','''    def clear_bias(self):
        with scope(self, Channel.ARM_BIAS, "bias_clear") as operation_id:
            if operation_id is not None:
                field_event(self, "clear_started", FieldKind.ARM_BIAS, FieldPhase.RESET, operation_id)
            self._clear_bias(operation_id)

    def _clear_bias(self, operation_id):
        errors = []'''),
('        if errors:\n            raise RuntimeError("ARM bias cleanup failed: " + "; ".join(errors))','''        if errors:
            field_event(self, "fault", FieldKind.ARM_BIAS, FieldPhase.FAULT, operation_id,
                        ok=False, detail="; ".join(errors))
            raise RuntimeError("ARM bias cleanup failed: " + "; ".join(errors))
        field_event(self, "clear_ack", FieldKind.ARM_BIAS, FieldPhase.RESET, operation_id,
                    kind=ValueKind.REQUESTED, bias_mT=0., detail="DAC-zero and gate-off writes acknowledged")'''),
('        errors, gate = [], None\n        if not isinstance','''        with scope(self, Channel.ARM_BIAS, "bias_off_verify") as operation_id:
            return self._verify_bias_off(operation_id)

    def _verify_bias_off(self, operation_id):
        errors, gate = [], None
        if not isinstance'''),
('        self.last_off_record = record\n        return record','''        self.last_off_record = record
        field_event(self, "fault" if errors else "off", FieldKind.ARM_BIAS,
                    FieldPhase.FAULT if errors else FieldPhase.OFF, operation_id, ok=not errors,
                    output_off_verified=not errors, detail="; ".join(errors))
        return record'''),
])
p = root / 'motion_capture.py'
edit(p, [
('from __future__ import annotations\n','from __future__ import annotations\n\nfrom .twin.feed import capture_reading\nfrom .twin.producers import emit\n'),
('        join_timeout_s: float | None = None,','        join_timeout_s: float | None = None,\n        twin_feed=None,\n        twin_capture_context=None,'),
('        self._client = client','        self._twin_feed = twin_feed\n        self._twin_capture_context = twin_capture_context\n        self._client = client'),
('            self._traces.append(trace)','''            self._traces.append(trace)
            if self._twin_capture_context is not None:
                emit(self, "capture_complete", lambda stamp: capture_reading(
                    stamp, trace, **self._twin_capture_context,
                ))'''),
])
