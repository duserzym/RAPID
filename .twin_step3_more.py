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
edit(p, [
('from __future__ import annotations\n','from __future__ import annotations\n\nfrom .twin.model import Channel, SquidEventKind, SquidReading\nfrom .twin.producers import emit, scope, squid_event\n'),
('        observation_sink: Callable[[SquidObservation, float], None] | None = None,','        observation_sink: Callable[[SquidObservation, float], None] | None = None,\n        twin_feed=None,'),
('        self._observation_sink = observation_sink','        self._observation_sink = observation_sink\n        self._twin_feed = twin_feed'),
('        if self._observation_sink is not None:', '''        emit(self, "observation", lambda stamp: SquidReading(
            stamp, latch_id=observation.latch_id, role=observation.role, range_label=observation.range_label,
            counts=tuple(axis.counts for axis in observation.axes),
            dvm_v=tuple(axis.dvm for axis in observation.axes),
            moment_emu=tuple(value * cfg.range_factor for value in observation.calibrated_vector),
            range_values=tuple(axis.range_value for axis in observation.axes),
            lift_raw=observation.vertical_position, angle_deg=observation.turn_angle_deg,
        ))
        if self._observation_sink is not None:'''),
('        started_iso = self._clock.now().isoformat()\n        try:\n            self._turn_to', '''        started_iso = self._clock.now().isoformat()
        with scope(self, Channel.SQUID, "recovery", child=True) as operation_id:
            if validation is not None and not validation.passed:
                squid_event(self, SquidEventKind.DISCONTINUITY, operation_id=operation_id,
                            detail=validation.reason)
            squid_event(self, SquidEventKind.RECOVERY_STARTED, operation_id=operation_id)
            try:
                record = self._recover_flux(validation, attempt, cfg, log, started_iso)
            except Exception as exc:
                squid_event(self, SquidEventKind.RECOVERY_FAILED, operation_id=operation_id, detail=str(exc))
                raise
            squid_event(self, SquidEventKind.RECOVERY_PASSED, operation_id=operation_id, detail=record.detail)
            return record

    def _recover_flux(self, validation, attempt, cfg, log, started_iso):
        try:
            self._turn_to'''),
])
p = root / 'squid_transport.py'
edit(p, [
('from __future__ import annotations\n','from __future__ import annotations\n\nfrom .twin.model import SquidEventKind, SquidReading, ValueKind\nfrom .twin.producers import emit, squid_event\n'),
('        communication_logger: CommunicationLogger | None = None,','        communication_logger: CommunicationLogger | None = None,\n        twin_feed=None,'),
('        self._latch_serial = 0', '        self._twin_feed = twin_feed\n        self._latch_serial = 0'),
('            self._communication_logger.sent(command, detail=f"clear/reset axis={axis}")','            self._communication_logger.sent(command, detail=f"clear/reset axis={axis}")\n        squid_event(self, SquidEventKind.RESET, axis=axis)'),
('    def latch(self, axis: str = "A"', '        squid_event(self, SquidEventKind.RANGE, kind=ValueKind.REQUESTED, axis=axis, range_label=range_label)\n\n    def latch(self, axis: str = "A"'),
('        return LatchResult(latch_id=self._latch_id, commands=tuple(commands))','        squid_event(self, SquidEventKind.LATCH, axis=axis, latch_id=self._latch_id)\n        return LatchResult(latch_id=self._latch_id, commands=tuple(commands))'),
('        return AxisReply(\n','        reply = AxisReply(\n'),
('            data_reply=str(sample.data_reply),\n        )','''            data_reply=str(sample.data_reply),
        )
        emit(self, f"axis:{axis}", lambda stamp: SquidReading(
            stamp, latch_id=reply.latch_id, role=f"raw {axis}",
        ))
        return reply'''),
])
