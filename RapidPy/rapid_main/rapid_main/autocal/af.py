"""AF planning and statistical evaluation. No hardware access."""
from dataclasses import asdict, replace
from hashlib import sha256
import json
import math
from statistics import mean, stdev

from rapid_main.af_treatment import plan_af_calibration_ramp, plan_calibrated_af_ramp
from rapid_main.config import AfDemagConfig
from rapid_main.transverse_scan import calibration_drive_points
from rapidpy_common.relay_wiring import load_relay_wiring

from .model import (
    ActiveCurve, AfPoint, CalibrationPreconditionError, CurveFit, CurveProposal,
    FixedDriveRamp, MeterChoice, Mode, PointResult, PreconditionCode, ProcedureId,
    Quality, QualityCheck, QualityLimits, RunPlan, Sweep,
)


def canonical_json(value) -> bytes:
    return json.dumps(value, sort_keys=True, separators=(",", ":"), ensure_ascii=False,
                      allow_nan=False).encode("utf-8")


def digest(value) -> str:
    return sha256(canonical_json(value)).hexdigest()


def matches_config_digest(config, expected):
    payload = asdict(config)
    if digest(payload) == expected:
        return True
    # Older apply intents predate the optional Hirst setting.
    return payload.pop("hirst_meter_profile") == {} and digest(payload) == expected


def finite(value) -> bool:
    return type(value) in (int, float) and math.isfinite(value)


def effective_config(config, coil, cap):
    af = asdict(config.af_demag)
    effective = {key: value for key, value in af.items() if key not in {
        "axial_hardware_field_cap_mT", "transverse_hardware_field_cap_mT",
        "ramp_speed", "peak", "tumble",
    }}
    effective["hardware_field_cap_mT"] = cap
    other = "transverse" if coil.value == "AXIAL" else "axial"
    for field in ("calibration", "calibrated", "min_mT", "max_mT", "calibration_record_id",
                  "drive_calibration", "drive_calibration_by_hz"):
        del effective[f"{other}_{field}"]
    # Preserve hashes of plans and evidence created before drive guards were added.
    name = coil.value.lower()
    defaults = AfDemagConfig()
    for key in (f"{name}_drive_calibration", f"{name}_drive_calibration_by_hz", "guard_enabled",
                "guard_drive_margin", "guard_settle_s", "guard_tolerance"):
        if effective[key] == getattr(defaults, key):
            del effective[key]
    return {"af_demag": effective, "motor_station": asdict(config.motor_station)}


def hardware_config(config, coil, cap):
    effective = effective_config(config, coil, cap)
    af = effective["af_demag"]
    for name in ("calibration", "calibrated", "min_mT", "max_mT", "calibration_record_id"):
        del af[f"{coil.value.lower()}_{name}"]
    af.pop(f"{coil.value.lower()}_drive_calibration", None)
    af.pop(f"{coil.value.lower()}_drive_calibration_by_hz", None)
    return effective


def station_profile(config, request, cap, identity):
    profile = {
        "identity": identity,
        "hardware": hardware_config(config, request.procedure_id.coil, cap),
        "meter_choice": request.meter_choice,
        "serial_port": request.serial_port,
    }
    if request.meter_choice == MeterChoice.HIRST_SERIAL and config.hirst_meter_profile:
        profile["hirst_meter_profile"] = config.hirst_meter_profile
    try:
        profile["relay_wiring"] = load_relay_wiring(asdict(config.af_demag)).to_dict()
    except ValueError:
        profile["relay_wiring"] = None
    return profile


def _refuse(code, message):
    raise CalibrationPreconditionError(code, message)


def _drive_grid(request):
    if (not isinstance(request.procedure_id, ProcedureId) or not isinstance(request.meter_choice, MeterChoice)
            or type(request.repeats) is not int or not 2 <= request.repeats <= 5
            or type(request.point_count) is not int or type(request.include_down) is not bool):
        _refuse(PreconditionCode.INVALID_REQUEST, "Select a valid AF procedure, meter and repeat count (2–5).")
    if request.meter_choice == MeterChoice.HIRST_SERIAL:
        if type(request.serial_port) is not int or not 1 <= request.serial_port <= 256:
            _refuse(PreconditionCode.INVALID_REQUEST, "Select a Hirst serial port between COM1 and COM256.")
    elif request.serial_port is not None:
        _refuse(PreconditionCode.INVALID_REQUEST, "USB auto-detection uses no serial port.")
    if request.procedure_id.verifies:
        if (request.min_drive_v is not None or request.max_drive_v is not None
                or request.include_down or request.point_count != 3):
            _refuse(PreconditionCode.INVALID_REQUEST, "Verification uses three fixed targets and no drive interval.")
        return ()
    if not all(map(finite, (request.min_drive_v, request.max_drive_v))):
        _refuse(PreconditionCode.INVALID_REQUEST, "Enter finite drive endpoints.")
    try:
        return calibration_drive_points(request.procedure_id.coil.value.lower(), request.min_drive_v,
                                        request.max_drive_v, request.point_count)
    except ValueError as exc:
        _refuse(PreconditionCode.INVALID_REQUEST, str(exc))


def _active_curve(af, name, registry_curve):
    if not getattr(af, f"{name}_calibrated") or not af.calibration_source.strip():
        return None
    try:
        knots = tuple(tuple(pair) for pair in getattr(af, f"{name}_calibration"))
        low, high = (getattr(af, f"{name}_{bound}_mT") for bound in ("min", "max"))
        if (len(knots) < 2 or any(len(pair) != 2 or not all(map(finite, pair)) for pair in knots)
                or any(x < 0 or y <= 0 for x, y in knots)
                or any(b[0] <= a[0] or b[1] <= a[1] for a, b in zip(knots, knots[1:]))
                or not all(map(finite, (low, high))) or not 0 <= low < high):
            return None
    except TypeError:
        return None
    record_id = getattr(af, f"{name}_calibration_record_id")
    source = af.calibration_source
    if record_id is not None:
        source = registry_curve(record_id, knots, low, high) if registry_curve else None
        if source is None:
            return None
    values = dict(knots=knots, min_mT=low, max_mT=high, source=source, registry_id=record_id)
    return ActiveCurve(**values, sha256=digest(values))


def build_plan(request, config, *, mode=Mode.LIVE, operator=None, identity=None,
               limits=QualityLimits(), registry_curve=None, simulated_cap_mT=10.0):
    drives = _drive_grid(request)
    coil = request.procedure_id.coil
    name = coil.value.lower()
    af = config.af_demag
    try:
        pauses = (af.settle, af.tumble_pause)
        scale = config.motor_station.lift_counts_per_cm
        if (any(not finite(v) or v < 0 for v in pauses) or not finite(scale) or scale <= 0
                or type(af.coil_position) is not int or af.coil_position >= 0):
            raise ValueError("Configure AF timing, a calibrated negative lift position and a positive lift scale.")
        low_cool, high_cool = af.calibration_cooling()
        if (any(not finite(v) or v <= 0 for v in asdict(limits).values())
                or any(getattr(limits, f"{key}_warn_pct") >= getattr(limits, f"{key}_fail_pct")
                       for key in ("repeat", "hysteresis", "residual", "drift"))):
            raise ValueError("Invalid AF quality thresholds.")
        cap = af.hardware_field_cap(name)
        fixed = tuple(FixedDriveRamp.from_request(plan_af_calibration_ramp(name, drive, af)) for drive in drives)
        if not drives:
            ceiling = getattr(af, f"{name}_ramp_max_v") / (2 if name == "transverse" else 1)
            plan_af_calibration_ramp(name, ceiling, af)
        if cap == 0 and mode == Mode.SIMULATED:
            cap = simulated_cap_mT
        if not finite(cap) or cap < 0:
            raise ValueError("Invalid AF hardware field cap.")
        effective = effective_config(config, coil, cap)
        profile = station_profile(config, request, cap, identity)
        config_sha, station_sha = digest(effective), digest(profile)
    except (ValueError, TypeError, AttributeError, OverflowError) as exc:
        _refuse(PreconditionCode.INVALID_SETTINGS, str(exc))
    if cap == 0:
        _refuse(PreconditionCode.FIELD_CAP_REQUIRED, "A qualified positive hardware field cap is required.")

    active = _active_curve(af, name, registry_curve)
    monitor = getattr(af, f"{name}_monitor_max_v")
    if request.procedure_id.verifies:
        if active is None:
            _refuse(PreconditionCode.ACTIVE_CURVE_REQUIRED, "Verification requires an eligible applied AF curve.")
        low = max(active.min_mT, active.knots[0][1], limits.comparison_floor_mT)
        high = min(active.max_mT, active.knots[-1][1], cap)
        if high <= low:
            _refuse(PreconditionCode.ACTIVE_CURVE_REQUIRED, "The applied AF curve has no usable verification interval.")
        points = []
        try:
            for index, fraction in enumerate((.2, .5, .8), 1):
                target = low + fraction * (high - low)
                ramp = plan_calibrated_af_ramp("Verify AF curve", target, name, af)
                duration = (ramp.ramp_peak_v / ramp.slope_up_vps + ramp.hold_ms / 1000
                            + ramp.ramp_peak_v / ramp.slope_down_vps + 2 / ramp.frequency_hz)
                if not 0 < ramp.monitor_peak_v < monitor or duration >= 90 or duration * ramp.io_rate_hz > 1_000_000:
                    raise ValueError("The verification target exceeds the monitor or capture limits.")
                points.append(AfPoint(index, Sweep.VERIFY, ramp.ramp_peak_v, target, ramp.monitor_peak_v, ramp))
        except (ValueError, ZeroDivisionError) as exc:
            _refuse(PreconditionCode.INVALID_SETTINGS, str(exc))
    else:
        points = [AfPoint(i, Sweep.UP, ramp.ramp_peak_voltage, None, None, ramp)
                  for i, ramp in enumerate(fixed, 1)]
        if request.include_down:
            points += [replace(point, index=i, sweep=Sweep.DOWN, pair_index=point.index)
                       for i, point in enumerate(reversed(points[:-1]), len(points) + 1)]
    operator = config.general.operator if operator is None else operator
    if mode == Mode.LIVE and (not isinstance(operator, str) or not operator.strip()):
        _refuse(PreconditionCode.OPERATOR_REQUIRED, "Sign in before starting live AF calibration.")
    plan = RunPlan(request, coil, mode, operator or "", station_sha, config_sha, "", active,
                   tuple(points), max(pauses), low_cool, high_cool, monitor, cap, limits)
    payload = asdict(plan)
    del payload["plan_sha256"]
    return replace(plan, plan_sha256=digest(payload))


def cooling_seconds(plan, monitor_v):
    if not finite(monitor_v) or not 0 < monitor_v < plan.monitor_limit_v:
        return max(plan.settle_s, plan.cool_max_s)
    fraction = min(1.0, max(0.0, (monitor_v / plan.monitor_limit_v - .4) / .4))
    return max(plan.settle_s, plan.cool_min_s + (plan.cool_max_s - plan.cool_min_s) * fraction)


def check_predicted_field(plan, point, predicted_mT):
    if predicted_mT is not None and predicted_mT > .9 * plan.field_limit_mT:
        _refuse(PreconditionCode.INVALID_REQUEST,
                f"UP point {point.index} at {point.target_drive_v:g} V predicts {predicted_mT:.4g} mT, "
                f"above 90% of the {plan.field_limit_mT:g} mT hardware cap.")


def active_field(active, monitor):
    if active is None:
        return None
    for (x0, y0), (x1, y1) in zip(active.knots, active.knots[1:]):
        if x0 <= monitor <= x1:
            field = y0 + (monitor - x0) / (x1 - x0) * (y1 - y0)
            if active.min_mT <= field <= active.max_mT:
                return field
    return None


def metric(code, index, value, warn, fail):
    magnitude = abs(value)
    # Treat floating-point noise at a decimal threshold as equality.
    quality = Quality.PASS
    if magnitude >= fail or math.isclose(magnitude, fail, rel_tol=1e-12):
        quality = Quality.FAIL
    elif magnitude >= warn or math.isclose(magnitude, warn, rel_tol=1e-12):
        quality = Quality.WARN
    return QualityCheck(code, quality, index, value, "%", warn, fail, code.replace("_", " ").capitalize())


def reduce_point(plan, point, meter_range, attempts, matched_up=None):
    fields = [abs(attempt.peak.signed_mT) for attempt in attempts]
    monitors = [attempt.monitor_peak_v for attempt in attempts]
    field, field_sd = mean(fields), stdev(fields)
    monitor, monitor_sd = mean(monitors), stdev(monitors)
    limits, index = plan.limits, point.index
    floor = limits.comparison_floor_mT
    checks = [metric(code, index, value, limits.repeat_warn_pct, limits.repeat_fail_pct)
              for code, value in (
                  ("field_repeatability", 100 * field_sd / max(abs(field), floor)),
                  ("monitor_repeatability", 100 * monitor_sd / max(abs(monitor), .002)),
              )]
    expected = point.target_field_mT if point.sweep == Sweep.VERIFY else active_field(plan.active, monitor)
    delta = None
    if expected is not None and expected >= floor:
        delta = 100 * (field - expected) / expected
        checks.append(metric("drift", index, delta, limits.drift_warn_pct, limits.drift_fail_pct))
    elif plan.active is None:
        checks.append(QualityCheck("no_prior_curve", Quality.PASS, index, None, "", None, None, "No prior curve"))
    else:
        checks.append(QualityCheck("no_overlap", Quality.WARN, index, None, "", None, None, "No overlap"))
    hysteresis = None
    if matched_up is not None:
        hysteresis = 100 * abs(field - matched_up.field_mean_mT) / max(abs(matched_up.field_mean_mT), floor)
        checks.append(metric("hysteresis", index, hysteresis, limits.hysteresis_warn_pct, limits.hysteresis_fail_pct))
    return PointResult(index, point.sweep, point.target_drive_v, meter_range.index, meter_range.full_scale_mT,
                       tuple(checks), len(attempts), field, field_sd, monitor, monitor_sd, expected, delta,
                       hysteresis_pct=hysteresis)


def evaluate(plan, results):
    results = list(results)
    checks = []
    fit = proposal = None
    up = [point for point in results if point.sweep == Sweep.UP]
    for direction, sign in ((Sweep.UP, 1), (Sweep.DOWN, -1)):
        points = [point for point in results if point.sweep == direction]
        if any(sign * (b.monitor_mean_v - a.monitor_mean_v) <= 0 or sign * (b.field_mean_mT - a.field_mean_mT) <= 0
               for a, b in zip(points, points[1:])):
            checks.append(QualityCheck("non_monotonic", Quality.FAIL, None, None, "", None, None,
                                       f"{direction} monitor and field means must be strictly monotonic."))
    if len(up) >= 2:
        x, y = zip(*[(point.monitor_mean_v, point.field_mean_mT) for point in up])
        xc, yc = mean(x), mean(y)
        variance = sum((v - xc) ** 2 for v in x)
        if variance > 0:
            slope = sum((a - xc) * (b - yc) for a, b in zip(x, y)) / variance
            intercept = yc - slope * xc
            residuals = tuple(b - (slope * a + intercept) for a, b in zip(x, y))
            fit = CurveFit(slope, intercept, math.sqrt(mean(v * v for v in residuals)), residuals)
            for point, residual in zip(up, residuals):
                limit = plan.limits
                check = metric("fit_residual", point.point_index,
                               100 * abs(residual) / max(abs(point.field_mean_mT), limit.comparison_floor_mT),
                               limit.residual_warn_pct, limit.residual_fail_pct)
                results[point.point_index - 1] = replace(point, residual_mT=residual, checks=(*point.checks, check))
        elif not checks:
            checks.append(QualityCheck("fit_unavailable", Quality.FAIL, None, None, "", None, None,
                                       "The monitor observations do not support a finite fit."))
        if len(results) == len(plan.points) and not checks and fit is not None:
            high = min(y[-1], plan.field_limit_mT)
            if high > y[0]:
                proposal = CurveProposal(plan.coil, tuple(zip(x, y)), y[0], high, plan.config_sha256)
    checks.extend(check for point in results for check in point.checks)
    return tuple(results), tuple(checks), fit, proposal


def worst_quality(checks):
    severity = (Quality.PASS, Quality.WARN, Quality.FAIL)
    return max((check.quality for check in checks), default=Quality.PASS, key=severity.index)
