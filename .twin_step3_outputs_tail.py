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

p = root / 'arm_bias.py'
edit(p, [
('import uuid\n','''import uuid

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

