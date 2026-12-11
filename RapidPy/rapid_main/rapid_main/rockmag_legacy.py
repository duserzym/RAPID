"""VB6 Rockmag routine CSV interchange and individual anisotropy AF passes."""

from dataclasses import dataclass
import math
from pathlib import Path
import re

from .af_treatment import AfPass, AfTreatmentPlan, plan_calibrated_af_ramp
from .io.sequence_io import _atomic_write_text


_HEADER = ("Level,Bias Field (G),Spin Speed (rps),Hold Time (s),Mz (emu),Std. Dev. Z,Mz/Vol,"
           "Moment Susceptibility (emu/Oe),Mx (emu),Std. Dev. X,My (emu),Std. Dev. Y ")
_VARIANTS = {"UAFX1": ("transverse", 0), "UAFX2": ("transverse", 90), "UAFZ1": ("axial", 0),
             "ATAFX": ("axial", 0), "ATAFY": ("axial", 0), "ATAFZ": ("axial", 0)}
ANISOTROPY_AF_FAMILIES = frozenset(_VARIANTS)
_VARIANT_LABEL = re.compile(r"^(UAFX[12]|UAFZ1|ATAF[XYZ])\s*([+-]?\d+(?:\.\d+)?)\s*(MT|G)?$")


@dataclass(frozen=True)
class LegacyRockmagStep:
    step_type: str
    level: float
    bias_gauss: float
    spin_rps: float
    hold_s: float
    measure: bool
    measure_susceptibility: bool


def load_legacy_routine(path):
    steps = []
    for number, line in enumerate(Path(path).read_text(encoding="utf-8-sig", errors="surrogateescape").splitlines(), 1):
        if not line.strip() or line.startswith((" ", "Level,", "Instrument: ", "Time: ")):
            continue
        columns = line.split(",")
        try:
            step = "UAFZ1" if columns[0] == "UAFZ" else columns[0]
            if len(columns) < 10 or not re.fullmatch(r"[A-Za-z][A-Za-z0-9 ]*", step):
                raise ValueError("invalid step type or column count")
            level, bias, spin, hold, measure, susceptibility = (float(columns[i] or 0) for i in (1, 2, 3, 4, 5, 8))
            if not all(map(math.isfinite, (level, bias, spin, hold, measure, susceptibility))):
                raise ValueError("non-finite routine value")
            steps.append(LegacyRockmagStep(step, level, bias, spin, max(hold, 0), bool(measure), bool(susceptibility)))
        except ValueError as exc:
            raise ValueError(f"Legacy Rockmag CSV row {number}: {exc}") from exc
    return tuple(steps)


def save_legacy_routine(path, steps):
    lines = [_HEADER]
    for step in steps:
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9 ]*", step.step_type):
            raise ValueError("Invalid VB6 Rockmag step type.")
        physical = (step.level, step.bias_gauss, step.spin_rps, step.hold_s)
        if not all(map(math.isfinite, physical)) or step.hold_s < 0:
            raise ValueError("Rockmag values must be finite and hold time nonnegative.")
        measure = "1.00000000000001E-09" if step.measure else "0"
        susceptibility = "1.00000000001" if step.measure_susceptibility else "0"
        lines.append(",".join((step.step_type, *(str(value) for value in physical),
                               *(measure,) * 3, susceptibility, *(measure,) * 4)))
    _atomic_write_text(Path(path), "\r\n".join(lines) + "\r\n")


def parse_anisotropy_af(label):
    match = _VARIANT_LABEL.fullmatch(label.strip().upper())
    if match is None:
        return None
    variant, value, unit = match.groups()
    return variant, float(value) * (0.1 if unit == "G" else 1)


def plan_anisotropy_af(label, cfg, sample_height, *, orientation_confirmed=False):
    request = parse_anisotropy_af(label)
    if request is None:
        raise ValueError(f"Invalid anisotropy AF treatment {label!r}.")
    variant, field = request
    if variant.startswith("ATAF") and orientation_confirmed is not True:
        raise ValueError("aTAF requires an explicitly confirmed specimen mounting orientation and height.")
    if cfg.coil_position == 0 or sample_height <= 0:
        raise ValueError("AF coil position and specimen height must be configured.")
    target = math.floor(cfg.coil_position + sample_height / 2)
    if target == 0 or (target > 0) != (cfg.coil_position > 0):
        raise ValueError("Specimen centre would cross the configured AF coil side.")
    coil, angle = _VARIANTS[variant]
    ramp = plan_calibrated_af_ramp(label, field, coil, cfg)
    passes = (AfPass(angle, ramp),)
    if angle and field > 0:
        passes = (AfPass(0, plan_calibrated_af_ramp(label, 0, coil, cfg)), *passes)
    return AfTreatmentPlan(label, target, passes)
