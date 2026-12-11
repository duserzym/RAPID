"""Typed DC Peak input and the legacy turning-zero action."""

from dataclasses import dataclass
from datetime import datetime
import math

from rapidpy_common.gaussmeter import GaussmeterReading
from rapidpy_common.hardware import HardwareError

from .transverse_scan import ANGLE_TOLERANCE_DEG, _check_cancel


@dataclass(slots=True)
class TypedPeakReading(GaussmeterReading):
    source: str = "operator_entry"


class TypedPeakMeter:
    """Injected DC Peak source for the existing transverse scan protocol."""

    def __init__(self, request_value, *, cancelled, low_field_check=None):
        self.request_value = request_value
        self.cancelled = cancelled
        self.low_field_check = low_field_check
        self._next = "baseline"

    def connect(self, *, timeout_s):
        _check_cancel(self.cancelled)

    def disconnect(self):
        pass

    def set_mode(self, mode):
        if mode != 1:
            raise ValueError("Typed readings require 908A DC Peak mode.")

    def reset_peak(self):
        _check_cancel(self.cancelled)
        self._next = "baseline"

    def read(self, *, wait_for_new_data, sample_timeout_s):
        _check_cancel(self.cancelled)
        if self._next == "peak" and self.low_field_check is not None:
            self.low_field_check()
        value = self.request_value(self._next, self.cancelled)
        _check_cancel(self.cancelled)
        if value is None:
            raise InterruptedError("Typed gaussmeter reading cancelled.")
        reading = float(value)
        if not math.isfinite(reading) or (self._next == "peak" and reading <= 0):
            raise ValueError("Use a finite reading in mT and a positive DC peak.")
        self._next = "peak"
        return TypedPeakReading(reading, reading, 0, "mT", "T", 1, "DC Peak", 0, datetime.now())


def zero_at_measured_peak(station, result, *, cancelled, progress):
    """Move to the accepted scan peak and relabel it under its original transaction."""
    target = result.best.actual_deg

    def run(observations, _token):
        lift, current = station._stationary(observations)
        station._check_travel(result.plan, current)
        if abs(current - result.samples[-1].actual_deg) > ANGLE_TOLERANCE_DEG:
            raise HardwareError("The turning position changed since the verified scan.")
        progress(f"Turning to the measured peak at {target:.3f}° before relabeling zero")
        actual = station._move(result.plan, target, lift, observations, cancelled)
        _check_cancel(cancelled)
        counts = station.client.relabel_turning_zero(station.turning)
        final_lift, zero_angle = station._stationary(observations)
        if final_lift != lift or abs(observations[-1]["stationary_axes"]["turning"][-1]["position_raw"]) >= 10:
            raise HardwareError("Turning zero or the original lift position could not be verified.")
        observations.append({"peak_before_relabel_deg": actual, "zero_readback_counts": counts})
        return zero_angle

    actual, _, _ = station._transaction(
        {"action": "transverse_probe_zero_at_peak", "scan_record": result.record_id, "target_deg": target,
         "operator": station.config.general.operator}, run=run, previous_scan=result,
    )
    return actual
