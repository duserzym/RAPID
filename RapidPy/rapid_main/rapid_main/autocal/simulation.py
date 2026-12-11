"""Deterministic station and meter fixtures for practice and regression tests."""
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
import random
from threading import Event
import time
from uuid import uuid4

from rapidpy_common.adwin_af import AdwinRampResult
from rapidpy_common.hardware_safety import HardwareSafetyError
from rapid_main.config import AfDemagConfig, MotorStationConfig

from .meter import MeterQualification
from .model import MeterInfo, MeterRange, PeakMode, PeakSample


def seed_practice_station(config):
    """Prepare an isolated AF profile for No-Comm with no installed station calibration."""
    af = AfDemagConfig(
        enabled=True, coil_position=-1000, calibration_source="No-Comm practice profile",
        axial_relay_bit=1, transverse_relay_bit=2, io_rate_hz=1000, hold_peak_periods=5,
        ramp_up_min_ms=100, ramp_up_max_ms=200, ramp_down_min_periods=5,
        ramp_down_max_periods=30, ramp_down_periods_per_v=20,
    )
    for coil in ("axial", "transverse"):
        settings = dict(frequency_hz=50, ramp_up_vps=3, monitor_max_v=1, ramp_max_v=1,
                        hardware_field_cap_mT=10, min_mT=1, max_mT=5, calibrated=True,
                        calibration=[[.1, 1.], [.5, 5.]])
        for field, value in settings.items():
            setattr(af, f"{coil}_{field}", value)
    config.af_demag = af
    config.motor_station = MotorStationConfig(lift_counts_per_cm=100)


class VirtualClock:
    def __init__(self, *, pace=0.):
        self.seconds = 0.
        self.pace = pace
        self.epoch = datetime(2026, 1, 1, tzinfo=timezone.utc)

    def monotonic(self):
        return self.seconds

    def utc_now(self):
        return (self.epoch + timedelta(seconds=self.seconds)).isoformat()

    def wait(self, seconds, cancel: Event):
        if cancel.is_set() or (self.pace and cancel.wait(seconds * self.pace)):
            raise InterruptedError("Sweep stopped.")
        self.seconds += seconds


@dataclass(frozen=True, slots=True)
class SimulatedSafety:
    treatment_id: str
    safe_state_confirmed: bool
    cleanup_error: str
    simulated: bool = True


class SimulatedStation:
    def __init__(self, *, height=-1000, profile="clean", on_ramp=None):
        self.pose = height, 0.
        self.profile, self.on_ramp = profile, on_ramp
        self.last_point = None
        self.ramps = []
        self.off_calls = 0
        self.pose_calls = 0
        self.pending_operation = None

    def pending(self):
        return self.pending_operation

    def field_off(self):
        self.off_calls += 1
        if self.profile == "recovery_fault" and self.ramps:
            raise HardwareSafetyError("Simulated field-off readback fault.")
        return {"safe_state_confirmed": True, "outputs_zero_confirmed": True, "simulated": True}

    def stationary_pose(self):
        self.pose_calls += 1
        return self.pose

    def ramp(self, point, *, cancelled):
        if cancelled():
            raise InterruptedError("Sweep stopped.")
        self.last_point = point
        self.ramps.append(point.index)
        if self.on_ramp is not None:
            self.on_ramp(point)
        if self.profile == "cancellation" or cancelled():
            raise InterruptedError("Sweep stopped.")
        return AdwinRampResult(100, 100, 20, 80, point.expected_monitor_v or point.target_drive_v,
                               point.target_drive_v, 1., .001, 20.)

    def temperature_c(self):
        return None

    def _cleanup(self, before_finish):
        failures = []
        for proof in (self.field_off, self.stationary_pose):
            try:
                proof()
            except Exception as exc:
                failures.append(str(exc))
        result = SimulatedSafety("simulation-" + uuid4().hex, not failures, ". ".join(failures))
        before_finish(result)
        if failures:
            raise HardwareSafetyError(result.cleanup_error)
        self.pending_operation = None
        return result.treatment_id

    def run(self, operation, body, *, before_finish):
        self.pending_operation = {"family": "station_diagnostic", "plan": operation}
        try:
            result = body(self)
        finally:
            record_id = self._cleanup(before_finish)
        return result, record_id, ""

    def recover(self, *, before_finish):
        return None, self._cleanup(before_finish), ""


class SimulatedPeakMeter:
    arm_settle_s = 0.
    post_ramp_s = .5

    def __init__(self, station, *, profile="clean", clock=None, seed=1, drift_pct=None,
                 ranges=(MeterRange(2, 30., .001), MeterRange(1, 100., .001))):
        self.station, self.profile = station, profile
        self.clock = clock or VirtualClock()
        self.random = random.Random(seed)
        self.drift_pct = 6. if drift_pct is None and profile == "drift" else (drift_pct or 0.)
        self.qualification = MeterQualification(MeterInfo(
            "simulation", "Seeded AF meter", "simulated-endpoint", "1", f"simulation-{profile}",
            PeakMode.AC_PEAK, ranges, True,
        ))
        self.range_index = None
        self.armed = False
        self.closed = False

    def connect(self, *, timeout_s):
        return self.qualification.info

    def configure(self, range_index, mode):
        self.range_index = range_index
        self.armed = False

    def zero(self, *, wait, cancel):
        wait(0, cancel)

    def arm_peak(self):
        self.armed = True

    def read_fresh(self, *, timeout_s, after_monotonic_s):
        armed, self.armed = self.armed, False
        field, overload = .01, False
        if armed:
            point = self.station.last_point
            field = (point.target_field_mT or 10 * point.target_drive_v) * (1 + self.drift_pct / 100)
            field += self.random.uniform(-.0005, .0005) if not point.target_field_mT else 0.
            scale = next(r.full_scale_mT for r in self.qualification.info.ranges if r.index == self.range_index)
            overload = self.profile == "saturation" or field >= scale
        return PeakSample(self.clock.utc_now(), None, self.range_index, PeakMode.AC_PEAK,
                          None if overload else field, "mT", None, None if overload else field,
                          overload, True, True)

    def close(self):
        self.closed = True


class PacedClock:
    monotonic = staticmethod(time.monotonic)

    def __init__(self, pace=1.):
        self.pace = pace

    @staticmethod
    def utc_now():
        return datetime.now(timezone.utc).isoformat()

    def wait(self, seconds, cancel):
        if cancel.wait(seconds * self.pace):
            raise InterruptedError("Sweep stopped.")
