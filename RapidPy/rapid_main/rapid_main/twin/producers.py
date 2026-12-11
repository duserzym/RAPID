"""Translate existing producer evidence into the epoch-scoped twin feed."""
from __future__ import annotations

from contextlib import nullcontext
from itertools import count

from .model import (
    Axis, AxisSample, Channel, FieldKind, FieldReading, MoveIntent, MoveMode,
    MotionPhase, Provenance, Ramp, SquidEvent, ValueKind,
)


def feed_for(owner):
    # Some unavailable adapters handle every unknown attribute as a device error.
    return getattr(owner, "__dict__", {}).get("_twin_feed")


def emit(owner, event, build, *, kind=ValueKind.OBSERVED, operation_id=None, simulated=None):
    feed = feed_for(owner)
    if simulated is None:
        simulated = getattr(type(owner), "simulated", None)
        if isinstance(simulated, property):
            simulated = owner.__dict__.get("_simulated")
    if feed is not None and (simulated is None or (feed.provenance is Provenance.SIMULATED) == simulated):
        feed.emit(event, build, kind=kind, operation_id=operation_id)


def scope(owner, channel, role, *, child=False):
    feed = feed_for(owner)
    return feed.operation_scope(channel, role, child=child) if feed is not None else nullcontext(None)


def squid_event(owner, event_kind, *, kind=ValueKind.OBSERVED, operation_id=None, **details):
    emit(owner, event_kind.name.lower(), lambda stamp: SquidEvent(stamp, event_kind, **details),
         kind=kind, operation_id=operation_id)


def field_event(owner, event, field, phase, operation_id, *, kind=ValueKind.OBSERVED, **details):
    if operation_id is not None:
        emit(owner, event, lambda stamp: FieldReading(stamp, field, phase, operation_id, **details),
             kind=kind, operation_id=operation_id)


def af_kind(coil):
    return FieldKind.AF_AXIAL if coil == "axial" else FieldKind.AF_TRANSVERSE


def af_event(owner, event, request, phase, operation_id, *, result=None, monitor_captured=False,
             kind=ValueKind.OBSERVED, **details):
    if operation_id is not None:
        emit(owner, event, lambda stamp: FieldReading(
            stamp, af_kind(request.active_coil), phase, operation_id,
            ramp=af_ramp(request, result, monitor_captured=monitor_captured),
            t_started_s=stamp.t_s if event == "start" else None, **details,
        ), kind=kind, operation_id=operation_id)


def af_ramp(request, result=None, *, monitor_captured=False):
    frequency = request.sine_freq_hz
    return Ramp(
        frequency_hz=frequency,
        up_v_s=request.slope_up,
        down_v_s=request.slope_down,
        hold_s=request.hold_ms / 1000,
        drive_peak_v=request.ramp_peak_voltage,
        monitor_target_v=request.peak_monitor_voltage,
        monitor_peak_v=getattr(result, "monitor_peak_v", None) if monitor_captured else None,
        drive_actual_peak_v=getattr(result, "ramp_peak_v", None),
        io_rate_hz=request.io_rate_hz,
        mode=request.ramp_mode,
        hold_periods=round(request.hold_ms * frequency / 1000),
        down_periods=round(request.ramp_peak_voltage * frequency / request.slope_down),
    )


class MotorFeedObserver:
    """Attached to the parser/writer owner, including a routed motor client."""

    def __init__(self, feed, *, chain=False):
        self.feed = feed
        self.axes = {1: Axis.CHAIN if chain else Axis.X, 2: Axis.TURN, 3: Axis.LIFT, 4: Axis.Y}
        self.reads = count(1)
        self.active = {}

    def __call__(self, event, axis_config, *values):
        if not self.feed.available:
            return
        axis = self.axes[axis_config.motor_id]
        if event in ("request", "halt_requested", "stop_requested"):
            self._request(event, axis, values)
            return
        operation_id = self.active.get(axis)
        event_kind = event
        fields = {}
        if event == "telemetry":
            reading, = values
            position = reading.actual_position
            fields = dict(velocity_raw=reading.velocity_1, position_error_raw=reading.position_error,
                          torque_raw=reading.actual_torque)
        elif event == "result":
            result, = values
            position = result.final_position
            if result.success:
                return  # The settle loop has already published its stop proof.
            fields = dict(phase=MotionPhase.FAULT, detail="Motion did not reach its target")
        else:
            position, = values
            if event in ("stopped", "homed"):
                fields = dict(phase=MotionPhase.STOPPED, homed=True if event == "homed" else None)
            elif event == "reference_reset":
                self.active.pop(axis, None)
        if event in ("position", "telemetry", "reference_reset", "homed"):
            event_kind = event if event == "reference_reset" else f"{event}:{next(self.reads)}"
            operation_id = None
        self.feed.emit(event_kind, lambda stamp: AxisSample(stamp, axis, position,
                       operation_id=operation_id, **fields), kind=ValueKind.OBSERVED,
                       operation_id=operation_id)
        if event == "stopped":
            self.active.pop(axis, None)

    def _request(self, event, axis, values):
        if event == "stop_requested" and axis in self.active:
            # A stop write inside wait_for_motor_stop follows the observed settle.
            # Its separate terminal proof is emitted by the wait's owner.
            return
        channel = Channel[axis.name]
        with self.feed.operation_scope(channel, "motor", child=True) as operation_id:
            if operation_id is None:
                return
            self.active[axis] = operation_id
            if event == "request":
                target, relative, velocity, acceleration = values
                values = dict(
                    command_raw=target, move_mode=MoveMode.RELATIVE if relative else MoveMode.ABSOLUTE,
                    velocity_native=velocity, acceleration_native=acceleration,
                )
            else:
                values = dict(phase=MotionPhase.HALT_REQUESTED)
            self.feed.emit("request" if event == "request" else "halt_requested",
                           lambda stamp: MoveIntent(stamp, axis, operation_id, **values),
                           kind=ValueKind.REQUESTED, operation_id=operation_id)
