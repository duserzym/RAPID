"""Qualified peak acquisition and explicit gaussmeter selection."""
from dataclasses import dataclass, replace
from datetime import datetime, timezone
import re
import time

from rapid_main.calibration_registry import CalibrationRegistryError
from rapid_main.config import serial_port_key
from rapidpy_common.gaussmeter import GaussmeterClient, GaussmeterError, GaussmeterTimeoutError

from .af import finite
from .evidence import decoded
from .model import CalibrationPreconditionError, MeterChoice, MeterInfo, PeakMode, PeakSample, PreconditionCode


def utc_now():
    return datetime.now(timezone.utc).isoformat()


def unqualified(message):
    return CalibrationPreconditionError(PreconditionCode.METER_UNQUALIFIED, message)


def signed_mT(value, unit):
    scale = {"t": 1000, "mt": 1, "g": .1, "kg": 100}.get(unit.strip().casefold())
    if scale is None or not finite(value) or not finite(value * scale):
        raise ValueError("Peak reading must use finite T, mT, G or kG units.")
    return value * scale


def check_port(config, port):
    ports = config.instrument_serial_ports()
    ports.pop("Hirst gaussmeter", None)
    if f"COM{port}" in map(serial_port_key, ports.values()):
        raise CalibrationPreconditionError(PreconditionCode.PORT_CONFLICT, f"COM{port} is reserved by the station.")


@dataclass(frozen=True, slots=True)
class MeterQualification:
    info: MeterInfo
    polarity: int | None = None
    overload_upper_mT: float | None = None
    range_zero_qualified: bool = False
    read_after_off: bool = True

    def validate(self):
        info = self.info
        if (not all(isinstance(v, str) and v.strip() for v in
                    (info.backend, info.model, info.identity, info.qualification_id))
                or not isinstance(info.peak_mode, PeakMode)
                or not info.ranges
                or any(type(r.index) is not int or not 0 <= r.index <= 255 or not finite(r.full_scale_mT)
                       or not finite(r.resolution_mT) or not 0 < r.resolution_mT < r.full_scale_mT
                       for r in info.ranges)
                or len({r.index for r in info.ranges}) != len(info.ranges)
                or any(a.full_scale_mT >= b.full_scale_mT for a, b in zip(info.ranges, info.ranges[1:]))):
            raise unqualified("The meter profile needs an identity and strictly ordered qualified fixed ranges.")
        if info.peak_mode == PeakMode.DC_PEAK:
            if type(self.polarity) is not int or self.polarity not in {-1, 1}:
                raise unqualified("DC peak requires a qualified signed polarity.")
            if any(r.index == 0 for r in info.ranges) and not self.range_zero_qualified:
                raise unqualified("Hirst range 0 is unavailable until explicitly qualified.")
        if (type(info.reports_over_range) is not bool
                or (self.overload_upper_mT is not None
                    and (not finite(self.overload_upper_mT) or self.overload_upper_mT <= 0))
                or (not info.reports_over_range and self.overload_upper_mT is None)):
            raise unqualified("An overload indicator or an independent field bound is required.")

    def validate_field_cap(self, field_cap_mT):
        self.validate()
        if not self.info.reports_over_range and self.overload_upper_mT > field_cap_mT:
            raise unqualified("The meter can under-read on overload and its independent bound exceeds the field cap.")


def configured_hirst_meter(request, config, probe_id):
    if request.meter_choice != MeterChoice.HIRST_SERIAL or not config.hirst_meter_profile:
        raise unqualified("Set hirst_meter_profile in RAPID config.json for the qualified probe, then select Hirst 908A (serial). "
                          "USB peak capture is unavailable in this build.")
    try:
        settings = dict(config.hirst_meter_profile)
        port = settings.pop("serial_port")
        installed_probe = settings.pop("probe_id")
        profile = decoded(MeterQualification, settings)
    except (CalibrationRegistryError, KeyError, TypeError, ValueError) as exc:
        raise unqualified(f"Correct hirst_meter_profile in RAPID config.json. {exc}") from exc
    if type(port) is not int or port != request.serial_port or installed_probe != probe_id:
        raise unqualified("The selected COM port and confirmed probe ID must match hirst_meter_profile in RAPID config.json.")
    info = profile.info
    if (info.backend != "gm0" or info.peak_mode != PeakMode.DC_PEAK or info.reports_over_range
            or not info.firmware or not info.firmware.strip()):
        raise unqualified("hirst_meter_profile requires gm0 DC Peak, the qualified firmware and an independent overload bound.")
    profile.validate()

    def identify(client, selected_port, confirmed_probe):
        # gm0 exposes the connection state, while the operator qualifies and
        # confirms the probe and firmware installed on this physical endpoint.
        if client.connected and client.port == selected_port == port and confirmed_probe == installed_probe:
            return info.model, info.identity, info.firmware
        return None

    return {"hirst_profile": profile, "hirst_identity": identify}


class HirstPeakMeter:
    arm_settle_s = 1.0
    post_ramp_s = .5

    def __init__(self, client, qualification, *, identify, overload=None, clock=time.monotonic, utc=utc_now):
        self.client = client
        self.qualification = qualification
        self.identify = identify
        self.overload = overload
        self.clock, self.utc = clock, utc
        self.range_index = None

    def connect(self, *, timeout_s):
        profile = self.qualification
        profile.validate()
        info = profile.info
        if info.backend != "gm0" or info.peak_mode != PeakMode.DC_PEAK or (info.reports_over_range and self.overload is None):
            raise unqualified("Hirst AF calibration requires a qualified gm0 DC Peak profile.")
        self.client.connect(timeout_s=min(timeout_s, 5.0))
        if self.identify(self.client) != (info.model, info.identity, info.firmware):
            raise unqualified("The connected Hirst identity does not match the qualified probe and endpoint.")
        return info

    def _verify(self):
        if self.client.raw_settings() != (self.range_index, 1, 0):
            raise unqualified("Hirst fixed range, raw DC Peak mode or Tesla units did not match.")

    def configure(self, range_index, mode):
        if mode != PeakMode.DC_PEAK or range_index not in {r.index for r in self.qualification.info.ranges}:
            raise unqualified("Select a qualified Hirst DC Peak range.")
        self.range_index = range_index
        self.client.set_mode(1)
        self.client.set_units(0)
        self.client.set_range(range_index)
        self._verify()

    def zero(self, *, wait, cancel):
        wait(1., cancel)
        self.client.reset_peak()
        wait(1., cancel)
        self.client.null()
        wait(3., cancel)
        self._verify()

    def arm_peak(self):
        self._verify()
        self.client.reset_peak()

    def read_fresh(self, *, timeout_s, after_monotonic_s):
        self._verify()
        if self.clock() < after_monotonic_s:
            raise GaussmeterTimeoutError("Hirst fresh-data polling began before the requested acquisition time.")
        # A successful wait proves the driver's new-data flag. The local receipt
        # clock cannot establish when the instrument captured its held peak.
        reading = self.client.read(wait_for_new_data=True, sample_timeout_s=min(timeout_s, 2.))
        self._verify()
        if (reading.mode_index, reading.range_index, reading.units_index) != (1, self.range_index, 0):
            raise unqualified("Hirst range, mode or units changed during acquisition.")
        over_range = bool(self.overload(self.client, reading)) if self.overload else False
        field = None if over_range else signed_mT(reading.value, reading.units_label)
        return PeakSample(self.utc(), reading.timestamp.isoformat() if reading.timestamp else None, self.range_index,
                          PeakMode.DC_PEAK, reading.value if finite(reading.value) else None, reading.units_label,
                          reading.raw_value if finite(reading.raw_value) else None, field, over_range,
                          True, True)

    def close(self):
        self.client.disconnect()


class DetectedUsbMeter:
    """The shipped helper can identify USB but cannot capture a qualified peak."""

    def __init__(self, client_factory):
        self.factory, self.client = client_factory, None

    def connect(self, *, timeout_s):
        try:
            self.client = self.factory(backend="fwbell", mode=4)
            self.client.connect(timeout_s=min(timeout_s, 5.0))
        except GaussmeterError as exc:
            raise unqualified(f"Unable to identify a FW Bell USB meter. {exc}") from exc
        identity = self.client.identity
        if not identity or "\n" in identity or not re.search(r"(?:fw|bell|5100)", identity, re.IGNORECASE):
            raise unqualified("USB meter identity is unsupported or ambiguous.")
        raise unqualified("USB meter detected. Qualified AF peak mode unavailable.")

    def close(self):
        if self.client is not None:
            self.client.disconnect()


@dataclass(frozen=True, slots=True)
class BufferedPeak:
    samples: tuple[tuple[float, PeakSample], ...]
    covered_from_s: float
    covered_until_s: float


class QualifiedUsbPeakMeter:
    """AC Peak from an injected qualified instrument buffer on a common clock."""

    arm_settle_s = 0.
    post_ramp_s = .5

    def __init__(self, transport, qualification, *, clock=time.monotonic):
        self.transport, self.qualification, self.clock = transport, qualification, clock
        self.range_index = self.armed_s = None

    def connect(self, *, timeout_s):
        self.qualification.validate()
        info = self.qualification.info
        endpoints = self.transport.discover(timeout_s=min(timeout_s, 5.))
        if (info.peak_mode != PeakMode.AC_PEAK or not info.reports_over_range
                or tuple(endpoints) != ((info.model, info.identity, info.firmware),)):
            raise unqualified("USB requires one matching endpoint with qualified AC Peak coverage.")
        return info

    def _check(self):
        if self.transport.read_settings(timeout_s=2.) != (self.range_index, 4):
            raise unqualified("USB did not report the fixed range and true AC Peak mode.")

    def configure(self, range_index, mode):
        if mode != PeakMode.AC_PEAK or range_index not in {r.index for r in self.qualification.info.ranges}:
            raise unqualified("Select a qualified USB AC Peak range.")
        self.range_index, self.armed_s = range_index, None
        self.transport.configure(range_index, 4, timeout_s=2.)
        self._check()

    def zero(self, *, wait, cancel):
        self.transport.zero(timeout_s=20.)
        wait(0, cancel)

    def arm_peak(self):
        self._check()
        self.transport.arm(timeout_s=2.)
        self.armed_s = self.clock()

    def read_fresh(self, *, timeout_s, after_monotonic_s):
        self._check()
        if self.armed_s is None:
            sample = self.transport.baseline(timeout_s=timeout_s, after_monotonic_s=after_monotonic_s)
            self._validate(sample)
            return sample
        arm, self.armed_s = self.armed_s, None
        capture = self.transport.read_buffer(timeout_s=timeout_s)
        self._check()
        samples = capture.samples
        if (not samples or not finite(capture.covered_from_s) or not finite(capture.covered_until_s)
                or capture.covered_from_s > arm or capture.covered_until_s < after_monotonic_s
                or any(not finite(t) or not arm <= t <= capture.covered_until_s for t, _ in samples)
                or any(a[0] >= b[0] for a, b in zip(samples, samples[1:]))):
            raise unqualified("USB peak capture did not cover the ramp window.")
        for _, sample in samples:
            self._validate(sample)
        peak = max((sample for _, sample in samples),
                   key=lambda s: (s.over_range, abs(s.signed_mT or 0)))
        return replace(peak, signed_mT=None if peak.signed_mT is None else abs(peak.signed_mT))

    def _validate(self, sample):
        if (sample.mode != PeakMode.AC_PEAK or sample.range_index != self.range_index
                or not sample.fresh or not sample.coverage_ok
                or (not sample.over_range and not finite(sample.signed_mT))):
            raise unqualified("USB returned incompatible peak evidence.")

    def close(self):
        self.transport.close()


def open_peak_meter(request, config, probe_id, *, hirst_profile=None, hirst_identity=None,
                    hirst_overload=None, usb_factory=None, client_factory=GaussmeterClient):
    if request.meter_choice == MeterChoice.HIRST_SERIAL:
        check_port(config, request.serial_port)
        if hirst_profile is None or hirst_identity is None:
            raise unqualified("A qualified Hirst probe, endpoint and firmware profile is required.")
        hirst_profile.validate()
        client = client_factory(backend="gm0", port=request.serial_port, mode=1)
        return HirstPeakMeter(client, hirst_profile,
                             identify=lambda meter: hirst_identity(meter, request.serial_port, probe_id),
                             overload=hirst_overload)
    return usb_factory() if usb_factory else DetectedUsbMeter(client_factory)


def first_range(ranges, field_cap, prediction):
    if prediction is not None:
        return next((i for i, r in enumerate(ranges) if prediction <= .8 * r.full_scale_mT), None)
    return len(ranges) - 1 if field_cap < .9 * ranges[-1].full_scale_mT else None


def can_step_down(field_mT, smaller_range):
    return field_mT <= .7 * smaller_range.full_scale_mT


def near_range(field_mT, meter_range):
    return field_mT >= .9 * meter_range.full_scale_mT
