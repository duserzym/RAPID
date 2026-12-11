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

p = root / 'hardware_contracts.py'
edit(p, [
('from rapid_main.queue_compiler import validate_average_count','''from rapid_main.queue_compiler import validate_average_count
from .twin.model import Axis, ChangerReading, Source, WorkflowReading
from .twin.producers import MotorFeedObserver, emit'''),
('    def __init__(self) -> None:\n        self._step_count', '    def __init__(self, *, twin_feed=None) -> None:\n        self._twin_feed = twin_feed\n        self._step_count'),
('    def read_squid(self) -> tuple[float, float, float]:\n        x =', '    def set_twin_feed(self, feed):\n        self._twin_feed = feed\n\n    def read_squid(self) -> tuple[float, float, float]:\n        x ='),
('        del label\n        self._step_count += 1','''        self._step_count += 1
        emit(self, "simulated_step", lambda stamp: WorkflowReading(
            stamp, step_index=self._step_count - 1, label=label, phase="treated", confirmed=True,
        ))'''),
('        self._current_hole = int(hole)\n\n    def flip', '''        self._current_hole = int(hole)
        emit(self, "simulated_slot", lambda stamp: ChangerReading(stamp, observed_slot=self._current_hole))

    def flip'''),
('        self._flipped = not self._flipped\n','''        self._flipped = not self._flipped
        emit(self, "simulated_flip", lambda stamp: WorkflowReading(
            stamp, cup=self._current_hole, phase="flipped", confirmed=True, detail="Down" if self._flipped else "Up",
        ))
'''),
('        safety_store=None,\n    ) -> None:', '        safety_store=None,\n        twin_feeds=None,\n    ) -> None:'),
('        self._halt_check: Callable[[], bool] | None = None\n','''        self._halt_check: Callable[[], bool] | None = None
        if twin_feeds:
            self.set_twin_feeds(twin_feeds)
'''),
('        self._queue_coordinator = coordinator\n        self._safety_store = session.child_store','''        self._queue_coordinator = coordinator
        if getattr(self, "_twin_feeds", None):
            self._bind_queue_twin(coordinator)
        self._safety_store = session.child_store'''),
('    def _detach_queue_lifetime(self, session):\n        self._safety_store','''    def _detach_queue_lifetime(self, session):
        if getattr(self, "_twin_feeds", None):
            coordinator = self._queue_coordinator
            coordinator.table._twin_feed = coordinator.lift._twin_feed = None
            setter = getattr(coordinator.vacuum, "set_twin_feed", None)
            if setter is not None:
                setter(None)
        self._safety_store'''),
('            id_factory=lambda: f"susc-{uuid.uuid4().hex}",\n        )','''            id_factory=lambda: f"susc-{uuid.uuid4().hex}",
        )
        service._twin_feed = self._twin_source(Source.SUSCEPTIBILITY)'''),
('        circuit = self._pulse_irm.make_circuit(**options)\n        service =', '''        circuit = self._pulse_irm.make_circuit(**options)
        if (feed := self._twin_source(Source.IRM)) is not None:
            circuit._twin_feed = feed
        service ='''),
('            bias_mT=bias_mT,\n            **(', '            bias_mT=bias_mT,\n            **('),
('        with self._safety_operation("arm" if peak_af_mT is not None else "af", plan, bias_mT=bias_mT) as token:', '''        service._twin_feed = self._twin_source(Source.AF)
        with self._safety_operation("arm" if peak_af_mT is not None else "af", plan, bias_mT=bias_mT) as token:'''),
('                record = self._pulse_irm.make_circuit(**options).recover_safe_state(sample_id=sample_id, run_id=run_id)','''                circuit = self._pulse_irm.make_circuit(**options)
                if (feed := self._twin_source(Source.IRM)) is not None:
                    circuit._twin_feed = feed
                record = circuit.recover_safe_state(sample_id=sample_id, run_id=run_id)'''),
('''        self._bracketed_geometry_signature = signature
        self._acquisition_error = ""

    def set_instrument_monitor''','''        self._bracketed_geometry_signature = signature
        self._acquisition_error = ""
        if getattr(self, "_twin_feeds", None):
            self._bind_bracketed_twin()

    def _twin_source(self, source):
        return getattr(self, "_twin_feeds", {}).get(source)

    def set_twin_feeds(self, feeds):
        """Bind producer sessions for one epoch, or detach them with None."""
        self._twin_feeds = dict(feeds or {})
        hook = getattr(self._client, "set_twin_observer", None)
        if hook is not None:
            chain = self._config.motor_station.use_xy_table is False
            feed = self._twin_source(Source.MOTOR)
            hook(MotorFeedObserver(feed, chain=chain) if feed is not None else None)
        if self._arm_bias is not None:
            self._arm_bias._twin_feed = self._twin_source(Source.ARM)
        setter = getattr(type(self._af_demag), "set_twin_feed", None)
        if setter is not None:
            setter(self._af_demag, self._twin_source(Source.AF))
        if self._bracketed is not None:
            self._bind_bracketed_twin()
        if self._queue_coordinator is not None:
            self._bind_queue_twin(self._queue_coordinator)

    def _bind_queue_twin(self, coordinator):
        coordinator.table._twin_feed = coordinator.lift._twin_feed = self._twin_source(Source.CHANGER)
        setter = getattr(coordinator.vacuum, "set_twin_feed", None)
        if setter is not None:
            setter(self._twin_source(Source.VACUUM))

    def _bind_bracketed_twin(self):
        service = self._bracketed._service
        service._twin_feed = service._transport._twin_feed = self._twin_source(Source.SQUID)
        capture = service.motion_capture
        if capture is not None:
            feed = self._twin_source(Source.CAPTURE)
            capture._twin_feed = feed
            capture._twin_capture_context = None
            if feed is not None:
                geometry = feed.geometry
                lift = next(axis for axis in geometry.axes if axis.axis is Axis.LIFT)
                height = abs(self._sample_height() * lift.unit_per_count) if lift.unit_per_count is not None else None
                capture._twin_capture_context = dict(
                    lift_axis=lift, specimen_height_cm=height, squid_gain=service.config.axis_calibration,
                    range_factor=service.config.range_factor,
                )

    def set_instrument_monitor'''),
('            self._client.telemetry_position = monitor.position','            self._client.telemetry_position = monitor.position if monitor is not None else None'),
('    susceptibility_backend=None,\n) -> MeasurementAutomationBackend:', '    susceptibility_backend=None,\n    twin_feeds=None,\n) -> MeasurementAutomationBackend:'),
('        return NoCommBackend()\n    return QueueHardwareBackend(\n        config,\n        susceptibility_backend=susceptibility_backend,','''        return NoCommBackend(twin_feed=(twin_feeds or {}).get(Source.SIMULATOR))
    return QueueHardwareBackend(
        config,
        susceptibility_backend=susceptibility_backend,
        twin_feeds=twin_feeds,'''),
])
p = root / 'twin/feed.py'
edit(p, [
('    @property\n    def available(self)', '    @property\n    def geometry(self):\n        return self._store._state.snapshot.geometry\n\n    @property\n    def available(self)'),
])
p = root / 'measurement_worker.py'
edit(p, [
('from __future__ import annotations\n','''from __future__ import annotations

from .twin.model import SquidReading, SusceptibilityReading, ValueKind, WorkflowReading
from .twin.producers import emit
'''),
('        instrument_monitor=None,\n    ) -> None:', '        instrument_monitor=None,\n        twin_feed=None,\n    ) -> None:'),
('        self._instrument_monitor = instrument_monitor','        self._instrument_monitor = instrument_monitor\n        self._twin_feed = twin_feed\n        self._twin_step = None'),
('            self.step_started.emit(idx, label)','''            self._twin_step = idx
            self._observe_workflow("step_started", confirmed=False)
            self.step_started.emit(idx, label)'''),
('        self.phase_changed.emit(phase.value)','        self._observe_workflow(phase.value)\n        self.phase_changed.emit(phase.value)'),
('    def _emit_warning(self, message: str) -> None:\n        self._comm_warning(message)','''    def _observe_workflow(self, phase, *, confirmed=True, detail=""):
        emit(self, phase, lambda stamp: WorkflowReading(
            stamp, run_id=self._run_id, sample_id=self._meta.name,
            step_index=self._twin_step, step_count=len(self._labels), phase=phase, confirmed=confirmed,
            label=self._labels[self._twin_step] if self._twin_step is not None else None,
            detail=detail,
        ), kind=ValueKind.OBSERVED if confirmed else ValueKind.REQUESTED)

    def _emit_warning(self, message: str) -> None:
        self._observe_workflow("warning", confirmed=False, detail=str(message))
        self._comm_warning(message)'''),
('        self._error_messages.append(str(message))\n        if self._comm_logger','        self._error_messages.append(str(message))\n        self._observe_workflow("error", detail=str(message))\n        if self._comm_logger'),
('        if self._simulated and self._instrument_monitor is not None:\n            self._instrument_monitor.simulated_reading("Measurement", vector)','''        if self._simulated:
            emit(self, "simulated_xyz", lambda stamp: SquidReading(stamp, role="Measurement", moment_emu=vector),
                 simulated=True)
            if self._instrument_monitor is not None:
                self._instrument_monitor.simulated_reading("Measurement", vector)'''),
('        self._comm_received(susc, detail="read_susceptibility")','''        if not records:
            emit(self, "susceptibility", lambda stamp: SusceptibilityReading(
                stamp, phase="completed", corrected_cgs=susc, reported_units="CGS", ok=True,
            ), simulated=self._simulated)
        self._comm_received(susc, detail="read_susceptibility")'''),
])
p = root / 'twin/feed.py'
edit(p, [('    @property\n    def source_session', '    @property\n    def provenance(self):\n        return self._provenance\n\n    @property\n    def source_session')])
p = root / 'twin/producers.py'
edit(p, [
('    MotionPhase, Ramp, SquidEvent, ValueKind,','    MotionPhase, Provenance, Ramp, SquidEvent, ValueKind,'),
('def emit(owner, event, build, *, kind=ValueKind.OBSERVED, operation_id=None):\n    feed = feed_for(owner)\n    if feed is not None:', '''def emit(owner, event, build, *, kind=ValueKind.OBSERVED, operation_id=None, simulated=None):
    feed = feed_for(owner)
    if simulated is None:
        simulated = getattr(type(owner), "simulated", None)
        if isinstance(simulated, property):
            simulated = owner.__dict__.get("_simulated")
    if feed is not None and (simulated is None or (feed.provenance is Provenance.SIMULATED) == simulated):'''),
])
