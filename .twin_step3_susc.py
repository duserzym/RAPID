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

p = root / 'susceptibility_acquisition.py'
edit(p, [
('from __future__ import annotations\n','from __future__ import annotations\n\nfrom .twin.model import SusceptibilityReading, ValueKind\nfrom .twin.producers import emit\n'),
('        id_factory: Callable[[], str] | None = None,','        id_factory: Callable[[], str] | None = None,\n        twin_feed=None,'),
('        self._bridge = bridge','        self._twin_feed = twin_feed\n        self._bridge = bridge'),
('''            zero_reply = str(self._bridge.zero())''','''            self._observe_phase("bridge_zero")
            try:
                zero_reply = str(self._bridge.zero())
            except Exception as exc:
                self._observe_phase("bridge_zero", ok=False, detail=str(exc))
                raise'''),
('''                SusceptibilityPhase("bridge_zero", phase_started, self._now_iso(), True, zero_reply)
            )
            self._check_cancel()''','''                SusceptibilityPhase("bridge_zero", phase_started, self._now_iso(), True, zero_reply)
            )
            self._observe_phase("bridge_zero", ok=True, detail=zero_reply)
            self._check_cancel()'''),
('''            scaled = float(self._bridge.measure())
            if not math.isfinite(scaled):
                raise RuntimeError("Susceptibility bridge returned a non-finite value.")''','''            self._observe_phase("bridge_measure")
            try:
                scaled = float(self._bridge.measure())
                if not math.isfinite(scaled):
                    raise RuntimeError("Susceptibility bridge returned a non-finite value.")
            except Exception as exc:
                self._observe_phase("bridge_measure", ok=False, detail=str(exc))
                raise'''),
('            susceptibility = (','            self._observe_phase("bridge_measure", ok=True, scaled_raw=scaled)\n            susceptibility = ('),
('        self._last_record = record','''        self._last_record = record
        emit(self, "result", lambda stamp: SusceptibilityReading(
            stamp, phase=record.outcome, record_id=record.acquisition_id, scaled_raw=record.bridge_scaled_value,
            corrected_cgs=None if record.is_holder else record.susceptibility,
            reported_units="bridge scaled" if record.is_holder else "CGS", ok=succeeded, detail=record.error,
        ))'''),
('        started = self._now_iso()\n        try:\n            outcome = operation()', '        started = self._now_iso()\n        self._observe_phase(name)\n        try:\n            outcome = operation()'),
('            raise\n        phases.append(\n            SusceptibilityPhase(', '            self._observe_phase(name, ok=False, detail=str(exc))\n            raise\n        phases.append(\n            SusceptibilityPhase('),
('        return outcome\n\n    def _check_cancel','''        self._observe_phase(name, ok=True)
        return outcome

    def _observe_phase(self, name, *, ok=None, **details):
        event = "phase_enter" if ok is None else "phase_exit"
        emit(self, f"{event}:{name}", lambda stamp: SusceptibilityReading(stamp, phase=name, ok=ok, **details),
             kind=ValueKind.REQUESTED if ok is None else ValueKind.OBSERVED)

    def _check_cancel'''),
])



