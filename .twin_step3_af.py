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

p = root / 'acquisition.py'
edit(p, [('if validation is not None and not validation.passed:', 'if validation is not None and not validation.valid:')])
p = root / 'twin/producers.py'
edit(p, [
('getattr(result, "measured_monitor_peak_v", None)', 'getattr(result, "monitor_peak_v", None)'),
('getattr(result, "actual_ramp_peak_v", None)', 'getattr(result, "ramp_peak_v", None)'),
('        hold_periods=getattr(result, "hold_periods", round(request.hold_ms * frequency / 1000)),\n        down_periods=getattr(result, "down_periods", round(request.ramp_peak_voltage / request.slope_down * frequency)),','        hold_periods=round(request.hold_ms * frequency / 1000),\n        down_periods=round(request.ramp_peak_voltage * frequency / request.slope_down),'),
('def af_ramp(', '''def af_event(owner, event, request, phase, operation_id, *, result=None, monitor_captured=False,
             kind=ValueKind.OBSERVED, **details):
    if operation_id is not None:
        emit(owner, event, lambda stamp: FieldReading(
            stamp, af_kind(request.active_coil), phase, operation_id,
            ramp=af_ramp(request, result, monitor_captured=monitor_captured),
            t_started_s=stamp.t_s if event == "start" else None, **details,
        ), kind=kind, operation_id=operation_id)


def af_ramp('''),
])
p = root / 'af_treatment.py'
edit(p, [
('from __future__ import annotations\n','from __future__ import annotations\n\nfrom .twin.model import Channel, ValueKind, WorkflowReading\nfrom .twin.producers import af_kind, emit, scope\n'),
('sleep: Callable[[float], None] = time.sleep, clock=None, bias_adapter=None, bias_mT=None):','sleep: Callable[[float], None] = time.sleep, clock=None, bias_adapter=None, bias_mT=None,\n                 twin_feed=None):\n        self._twin_feed = twin_feed'),
('        def phase(name, operation, *, motion=False):\n            try:', '''        def phase(name, operation, *, motion=False):
            channel = Channel[af_kind(plan.passes[0].ramp.coil).name] if plan.passes else Channel.WORKFLOW
            with scope(self, channel, name, child=True) as operation_id:
                emit(self, f"phase_enter:{name}", lambda stamp: WorkflowReading(
                    stamp, run_id=run_id, sample_id=sample_id, label=plan.label, phase=name,
                ), kind=ValueKind.REQUESTED, operation_id=operation_id)
                return complete_phase(name, operation, motion, operation_id)

        def complete_phase(name, operation, motion, operation_id):
            try:'''),
('                phases.append(AfTreatmentPhase(name, True, self.clock().isoformat()))\n                return result','''                phases.append(AfTreatmentPhase(name, True, self.clock().isoformat()))
                emit(self, f"phase_exit:{name}", lambda stamp: WorkflowReading(
                    stamp, run_id=run_id, sample_id=sample_id, label=plan.label, phase=name, confirmed=True,
                ), operation_id=operation_id)
                return result'''),
('                phases.append(AfTreatmentPhase(name, False, self.clock().isoformat(), str(exc)))\n                raise','''                phases.append(AfTreatmentPhase(name, False, self.clock().isoformat(), str(exc)))
                emit(self, f"phase_exit:{name}", lambda stamp: WorkflowReading(
                    stamp, run_id=run_id, sample_id=sample_id, label=plan.label,
                    phase="error", confirmed=True, detail=f"{name}: {exc}",
                ), operation_id=operation_id)
                raise'''),
])
p = root / 'diagnostic_services.py'
edit(p, [
('from __future__ import annotations\n','''from __future__ import annotations

from .twin.model import (
    Axis, AxisSample, ChangerReading, Channel, FieldKind, FieldPhase, MotionPhase, MoveIntent,
    SquidReading, SusceptibilityReading, VacuumReading, ValueKind,
)
from .twin.producers import MotorFeedObserver, af_event, af_kind, emit, feed_for, field_event, scope
'''),
('class _BaseBackend(abc.ABC):','''class _BaseBackend(abc.ABC):
    def set_twin_feed(self, feed):
        self._twin_feed = feed
'''),
('    def apply_calibrated_af(self, ramp) -> str:\n        if self._controller', '''    def apply_calibrated_af(self, ramp) -> str:
        self.apply_calibrated_af_result(ramp)
        return self._status

    def apply_calibrated_af_result(self, ramp, *, capture_monitor_peak=False):
        if self._controller'''),
('        try:\n            options = {"should_cancel": self._halt_check} if self._halt_check is not None else {}\n            self._last_result = self._controller.run_ramp(request, **options)\n            result_payload = _adwin_ramp_result_payload(self._last_result)', '''        options = {"should_cancel": self._halt_check} if self._halt_check is not None else {}
        if capture_monitor_peak:
            options["capture_monitor_peak"] = True
        self._last_result = self._run_observed_ramp(request, ramp.field_mT, options)
        return self._finish_calibrated_af(ramp, self._last_result)

    def _run_observed_ramp(self, request, target_mT, options):
        # Shared ADwin is owned by calibration. Here "start" times the adapter
        # call, including initialization, and is only a model time reference.
        with scope(self, Channel[af_kind(request.active_coil).name], "af_ramp") as operation_id:
            af_event(self, "request", request, FieldPhase.REQUESTED, operation_id,
                     kind=ValueKind.REQUESTED, target_mT=target_mT)
            af_event(self, "start", request, FieldPhase.UP, operation_id,
                     kind=ValueKind.MODELLED, detail="Entered AF adapter", target_mT=target_mT)
            try:
                result = self._controller.run_ramp(request, **options)
            except Exception as exc:
                af_event(self, "fault", request, FieldPhase.FAULT, operation_id, ok=False, detail=str(exc))
                raise
            af_event(self, "result", request, FieldPhase.DOWN, operation_id, result=result, ok=True,
                     target_mT=target_mT, monitor_captured=options.get("capture_monitor_peak", False))
            return result

    def _finish_calibrated_af(self, ramp, result):
        result_payload = _adwin_ramp_result_payload(result)'''),
])
# Keep the original communication error path and success payload around the shared adapter call.
edit(p, [
('''        self._last_result = self._run_observed_ramp(request, ramp.field_mT, options)
        return self._finish_calibrated_af(ramp, self._last_result)

    def _run_observed_ramp''','''        try:
            self._last_result = self._run_observed_ramp(request, ramp.field_mT, options)
            result_payload = _adwin_ramp_result_payload(self._last_result)
        except Exception as exc:
            self._status = f"AF treatment failed: {exc}"
            self._communication_logger.error(f"AF treatment {ramp.label} failed: {exc}", payload=payload)
            raise
        self._communication_logger.received(result_payload, detail=f"AF treatment {ramp.label} completed")
        self._status = (
            f"AF completed: {ramp.field_mT:.3g} mT on {ramp.coil}, "
            f"{ramp.frequency_hz:.3g} Hz."
        )
        return self._last_result

    def _run_observed_ramp'''),
('''    def _finish_calibrated_af(self, ramp, result):
        result_payload = _adwin_ramp_result_payload(result)
        except Exception as exc:
            self._status = f"AF treatment failed: {exc}"
            self._communication_logger.error(
                f"AF treatment {ramp.label} failed: {exc}", payload=payload
            )
            raise
        self._communication_logger.received(
            result_payload,
            detail=f"AF treatment {ramp.label} completed",
        )
        self._status = (
            f"AF completed: {ramp.field_mT:.3g} mT on {ramp.coil}, "
            f"{ramp.frequency_hz:.3g} Hz."
        )
        return self._status

''',''),
('            result = self._controller.run_ramp(request, should_cancel=cancelled, capture_monitor_peak=True)', '            result = self._run_observed_ramp(request, None,\n                                             {"should_cancel": cancelled, "capture_monitor_peak": True})'),
('        self._controller.recover_safe_field()\n        self._status = "AF processes', '''        try:
            self._controller.recover_safe_field()
        except Exception as exc:
            self._observe_field_reset(FieldPhase.FAULT, str(exc), ok=False)
            raise
        self._observe_field_reset(FieldPhase.OFF, "DAC zero and relays off verified", verified=True, ok=True)
        self._status = "AF processes'''),
('            relay_word = self._controller.set_af_relays("off", one_chan_on=True)\n        except Exception as exc:', '            relay_word = self._controller.set_af_relays("off", one_chan_on=True)\n        except Exception as exc:\n            self._observe_field_reset(FieldPhase.FAULT, str(exc), ok=False)'),
('        self._status = "AF field reset confirmed."\n        return self._status', '''        self._observe_field_reset(FieldPhase.RESET, "Relays off verified")
        self._status = "AF field reset confirmed."
        return self._status

    def _observe_field_reset(self, phase, detail, *, verified=None, ok=None):
        for field in (FieldKind.AF_AXIAL, FieldKind.AF_TRANSVERSE):
            with scope(self, Channel[field.name], "af_reset") as operation_id:
                event = "fault" if ok is False else "off" if verified else "relay_reset"
                field_event(self, event, field, phase, operation_id,
                            detail=detail, ok=ok, output_off_verified=verified)'''),
])
