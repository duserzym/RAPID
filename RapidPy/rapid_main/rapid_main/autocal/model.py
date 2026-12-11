"""Immutable records shared by automated calibration and its operator surface."""
from dataclasses import asdict, dataclass
from enum import StrEnum, auto
from pathlib import Path
from typing import Callable, Protocol

from rapidpy_common.adwin_af import AdwinRampRequest, AdwinRampResult
from rapid_main.af_treatment import CalibratedAfRamp
from threading import Event


class Code(StrEnum):
    @staticmethod
    def _generate_next_value_(name, start, count, last_values):
        return name


class ProcedureId(StrEnum):
    AF_CURVE_AXIAL = "calibration/af-curve/axial"
    AF_CURVE_TRANSVERSE = "calibration/af-curve/transverse"
    AF_VERIFY_AXIAL = "verification/af-curve/axial"
    AF_VERIFY_TRANSVERSE = "verification/af-curve/transverse"

    @property
    def coil(self):
        return Coil(self.value.rsplit("/", 1)[1].upper())

    @property
    def verifies(self):
        return self.value.startswith("verification/")


class Coil(Code):
    AXIAL = auto()
    TRANSVERSE = auto()


class Sweep(Code):
    UP = auto()
    DOWN = auto()
    VERIFY = auto()


class Mode(Code):
    LIVE = auto()
    SIMULATED = auto()


class MeterChoice(Code):
    AUTO_USB = auto()
    HIRST_SERIAL = auto()


class PeakMode(Code):
    DC_PEAK = auto()
    AC_PEAK = auto()


class Stage(Code):
    PREPARE = auto()
    SWEEP = auto()
    REVIEW = auto()
    APPROVE = auto()


class RunState(Code):
    READY = auto()
    RUNNING = auto()
    STOPPING = auto()
    COMPLETE = auto()
    CANCELLED = auto()
    FAILED = auto()
    RECOVERY_REQUIRED = auto()


class Quality(Code):
    PASS = auto()
    WARN = auto()
    FAIL = auto()


class AttemptStatus(Code):
    ACCEPTED = auto()
    NEAR_RANGE = auto()
    OVER_RANGE = auto()
    REJECTED = auto()
    INTERRUPTED = auto()


class Activity(Code):
    IDLE = auto()
    ZEROING = auto()
    RAMPING = auto()
    READING = auto()
    COOLING = auto()
    RANGE_CHANGE = auto()
    STOPPING = auto()
    RECOVERING = auto()


class Operation(Code):
    NONE = auto()
    RUN = auto()
    RECOVER = auto()
    LIFECYCLE = auto()


class PreconditionCode(Code):
    INVALID_REQUEST = auto()
    INVALID_SETTINGS = auto()
    FIELD_CAP_REQUIRED = auto()
    ACTIVE_CURVE_REQUIRED = auto()
    OPERATOR_REQUIRED = auto()
    STATION_BUSY = auto()
    RECOVERY_REQUIRED = auto()
    CHALLENGE_REQUIRED = auto()
    CHALLENGE_EXPIRED = auto()
    CHALLENGE_INVALID = auto()
    CONFIRMATION_MISMATCH = auto()
    PLAN_CHANGED = auto()
    RESUME_INELIGIBLE = auto()
    METER_UNQUALIFIED = auto()
    PORT_CONFLICT = auto()
    THERMAL_UNAVAILABLE = auto()
    STORAGE_UNAVAILABLE = auto()


class CalibrationPreconditionError(ValueError):
    def __init__(self, code: PreconditionCode, message: str):
        super().__init__(message)
        self.code = code
        self.message = message


@dataclass(frozen=True, slots=True)
class Precondition:
    code: PreconditionCode
    satisfied: bool
    message: str


@dataclass(frozen=True, slots=True)
class ProcedureInfo:
    procedure_id: ProcedureId
    title: str
    coil: Coil
    can_propose_curve: bool
    last_run_id: str | None = None
    last_completed_utc: str | None = None
    last_quality: Quality | None = None
    last_mode: Mode | None = None


@dataclass(frozen=True, slots=True)
class SweepRequest:
    procedure_id: ProcedureId
    meter_choice: MeterChoice
    serial_port: int | None = None
    min_drive_v: float | None = None
    max_drive_v: float | None = None
    point_count: int = None
    repeats: int = None
    include_down: bool = False

    def __post_init__(self):
        if self.repeats is None:
            object.__setattr__(self, "repeats", 2 if getattr(self.procedure_id, "verifies", False) else 3)
        if self.point_count is None:
            object.__setattr__(self, "point_count", 3 if getattr(self.procedure_id, "verifies", False) else 5)


@dataclass(frozen=True, slots=True)
class QualityLimits:
    repeat_warn_pct: float = 2
    repeat_fail_pct: float = 5
    hysteresis_warn_pct: float = 3
    hysteresis_fail_pct: float = 7
    drift_warn_pct: float = 5
    drift_fail_pct: float = 10
    residual_warn_pct: float = 3
    residual_fail_pct: float = 7
    comparison_floor_mT: float = 0.1


@dataclass(frozen=True, slots=True)
class FixedDriveRamp:
    slope_up: float
    slope_down: float
    peak_monitor_voltage: float
    sine_freq_hz: float
    ramp_peak_voltage: float
    active_coil: str
    ramp_mode: int
    hold_ms: int
    ramp_down_mode: int
    io_rate_hz: float
    noise_level: int

    @classmethod
    def from_request(cls, request: AdwinRampRequest):
        return cls(**asdict(request))

    def request(self) -> AdwinRampRequest:
        return AdwinRampRequest(**asdict(self))


@dataclass(frozen=True, slots=True)
class AfPoint:
    index: int
    sweep: Sweep
    target_drive_v: float
    target_field_mT: float | None
    expected_monitor_v: float | None
    ramp: FixedDriveRamp | CalibratedAfRamp
    pair_index: int | None = None


@dataclass(frozen=True, slots=True)
class ActiveCurve:
    knots: tuple[tuple[float, float], ...]
    min_mT: float
    max_mT: float
    source: str
    registry_id: str | None
    sha256: str


@dataclass(frozen=True, slots=True)
class RunPlan:
    request: SweepRequest
    coil: Coil
    mode: Mode
    operator: str
    station_sha256: str
    config_sha256: str
    plan_sha256: str
    active: ActiveCurve | None
    points: tuple[AfPoint, ...]
    settle_s: float
    cool_min_s: float
    cool_max_s: float
    monitor_limit_v: float
    field_limit_mT: float
    limits: QualityLimits
    version: int = 1


@dataclass(frozen=True, slots=True)
class MountConfirmation:
    challenge_id: str
    operator: str
    plan_sha256: str
    confirmed_utc: str
    probe_id: str
    probe_mounted_aligned: bool
    cooling_active: bool
    work_area_clear: bool


@dataclass(frozen=True, slots=True)
class MeterRange:
    index: int
    full_scale_mT: float
    resolution_mT: float


@dataclass(frozen=True, slots=True)
class MeterInfo:
    backend: str
    model: str
    identity: str
    firmware: str | None
    qualification_id: str
    peak_mode: PeakMode
    ranges: tuple[MeterRange, ...]
    reports_over_range: bool


@dataclass(frozen=True, slots=True)
class PeakSample:
    host_utc: str
    instrument_time: str | None
    range_index: int
    mode: PeakMode
    source_value: float | None
    source_unit: str
    raw_value: float | None
    signed_mT: float | None
    over_range: bool
    fresh: bool
    coverage_ok: bool


@dataclass(frozen=True, slots=True)
class RepeatAttempt:
    point_index: int
    repeat_index: int
    attempt_index: int
    started_utc: str
    completed_utc: str
    baseline: PeakSample | None
    peak: PeakSample | None
    ramp_peak_v: float | None
    monitor_peak_v: float | None
    temperature_before_c: float | None
    temperature_after_c: float | None
    cooling_s: float
    outputs_off_verified: bool
    status: AttemptStatus
    detail: str


@dataclass(frozen=True, slots=True)
class QualityCheck:
    code: str
    quality: Quality
    point_index: int | None
    observed: float | None
    unit: str
    warn_at: float | None
    fail_at: float | None
    message: str


@dataclass(frozen=True, slots=True)
class PointResult:
    point_index: int
    sweep: Sweep
    target_drive_v: float
    range_index: int
    full_scale_mT: float
    checks: tuple[QualityCheck, ...]
    accepted_n: int
    field_mean_mT: float
    field_sd_mT: float
    monitor_mean_v: float
    monitor_sd_v: float
    active_expected_mT: float | None = None
    active_delta_pct: float | None = None
    residual_mT: float | None = None
    hysteresis_pct: float | None = None


@dataclass(frozen=True, slots=True)
class CurveFit:
    slope_mT_per_v: float
    intercept_mT: float
    rmse_mT: float
    residuals_mT: tuple[float, ...]


@dataclass(frozen=True, slots=True)
class CurveProposal:
    coil: Coil
    knots: tuple[tuple[float, float], ...]
    min_mT: float
    max_mT: float
    base_config_sha256: str


@dataclass(frozen=True, slots=True)
class RunReport:
    run_id: str
    plan: RunPlan
    started_utc: str
    completed_utc: str
    state: RunState
    quality: Quality
    meter: MeterInfo | None
    points: tuple[PointResult, ...]
    attempts: tuple[RepeatAttempt, ...]
    checks: tuple[QualityCheck, ...]
    fit: CurveFit | None
    proposal: CurveProposal | None
    evidence_path: Path
    artifact_path: Path | None
    safe_state_confirmed: bool
    safety_record_ids: tuple[str, ...]
    error: str


@dataclass(frozen=True, slots=True)
class RunEvent:
    run_id: str
    sequence: int
    utc: str
    stage: Stage
    state: RunState
    point_index: int | None
    total_points: int
    repeat_index: int | None
    repeat_total: int
    activity: Activity
    remaining_s: float | None
    text: str
    point: PointResult | None
    report: RunReport | None


@dataclass(frozen=True, slots=True)
class StationState:
    recovery_required: bool
    active_operation: Operation
    start_allowed: bool
    apply_allowed: bool
    reason: str


@dataclass(frozen=True, slots=True)
class RecordView:
    record_id: str
    run_id: str
    approved_utc: str
    valid_until_utc: str | None
    quality: Quality
    can_invalidate: bool


@dataclass(frozen=True, slots=True)
class CoilRecords:
    coil: Coil
    awaiting_apply: tuple[RecordView, ...]
    active: RecordView | None
    prior_approved: tuple[RecordView, ...]
    run_to_record: tuple[tuple[str, str], ...]


class PeakMeter(Protocol):
    def connect(self, *, timeout_s: float) -> MeterInfo: ...
    def configure(self, range_index: int, mode: PeakMode) -> None: ...
    def zero(self, *, wait: Callable[[float, Event], None], cancel: Event) -> None: ...
    def arm_peak(self) -> None: ...
    def read_fresh(self, *, timeout_s: float, after_monotonic_s: float) -> PeakSample: ...
    def close(self) -> None: ...


class StationSession(Protocol):
    def field_off(self) -> dict[str, object]: ...
    def stationary_pose(self) -> tuple[int, float]: ...
    def ramp(self, point: AfPoint, *, cancelled: Callable[[], bool]) -> AdwinRampResult: ...
    def temperature_c(self) -> float | None: ...


@dataclass(frozen=True, slots=True)
class RunContext:
    plan: RunPlan
    meter: PeakMeter
    station: StationSession
    cancel: Event
    wait: Callable[[float, Event], None]
    utc_now: Callable[[], str]
    monotonic: Callable[[], float]
    record_attempt: Callable[[RepeatAttempt], None]
