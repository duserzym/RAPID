"""Station settings, Bartington air correction, and measurement CSV."""
from __future__ import annotations

from configparser import ConfigParser
import csv
from dataclasses import dataclass
from datetime import datetime, timezone
import math
from pathlib import Path
import re

from rapid_main.susceptibility_transport import SusceptibilityTransportConfig


# VB6 Help/index.html lists moment susceptibility in emu/Oe.
CGS_TO_SI = 4 * math.pi * 1e-6
CGS_UNITS = "emu/Oe (CGS)"
SI_UNITS = "m³ (SI)"
_COM_PORT = re.compile(r"COM[1-9][0-9]*")
# Bartington DS0020 gives the MS2B cycle times for the physical switch settings.
_MEASUREMENT_PERIODS = {("CGS", "1.0"): 1.2, ("SI", "1.0"): 1.5,
                        ("CGS", "0.1"): 12.0, ("SI", "0.1"): 15.0}


def zero_settle_timeout(meter_units: str, meter_range: str) -> float:
    """Allow a complete silent zero cycle plus the VB6 one-second margin."""
    return _MEASUREMENT_PERIODS[meter_units, meter_range] + 1.0


@dataclass(frozen=True)
class MeterSettings:
    port: str = "COM7"
    framing: str = "1200,N,8,2"
    scale_factor: float = 1.0
    moment_factor_cgs: float = 0.0000097914

    def transport_config(self) -> SusceptibilityTransportConfig:
        if not _COM_PORT.fullmatch(self.port):
            raise ValueError("Select a Windows COM port.")
        try:
            baud, parity, bits, stops = self.framing.upper().split(",")
            config = SusceptibilityTransportConfig(
                self.port, int(baud), parity.strip(), int(bits), float(stops),
                scale_factor=self.scale_factor, vb6_timing=True,
            )
        except ValueError as exc:
            raise ValueError("Enter serial settings as baud,parity,data bits,stop bits.") from exc
        config.validate()
        if not math.isfinite(self.moment_factor_cgs) or self.moment_factor_cgs <= 0:
            raise ValueError("The CGS moment factor must be finite and positive.")
        return config

    @classmethod
    def from_ini(cls, path: str | Path) -> MeterSettings:
        parser = ConfigParser(interpolation=None, strict=False)
        with Path(path).open(encoding="utf-8-sig", errors="replace") as stream:
            parser.read_file(stream)
        port = parser.getint("COMPorts", "COMPortSusceptibility")
        settings = cls(
            port=f"COM{port}",
            framing=parser.get("COMPorts", "SusceptibilitySettings", fallback="9600,N,8,2"),
            scale_factor=parser.getfloat(
                "SusceptibilityCalibration", "SusceptibilityScaleFactor", fallback=1.0,
            ),
            moment_factor_cgs=parser.getfloat(
                "SusceptibilityCalibration", "SusceptibilityMomentFactorCGS",
                fallback=cls().moment_factor_cgs,
            ),
        )
        settings.transport_config()
        return settings


def port_options(detected_ports, configured: str) -> list[tuple[str, str]]:
    descriptions = {port.device.upper(): port.description for port in detected_ports}
    ports = {*descriptions, configured, *(f"COM{number}" for number in range(3, 11))}
    result = []
    for port in sorted(filter(_COM_PORT.fullmatch, ports), key=lambda name: int(name[3:])):
        number = int(port[3:])
        if 3 <= number <= 10:
            position = number - 3
            detail = f"card position {position} (P{position} / P{position + 1})"
        else:
            detail = descriptions.get(port) or "card position unavailable"
        result.append((port, f"{port} · {detail}"))
    return result


@dataclass(frozen=True)
class MeterReading:
    timestamp: datetime
    scaled_value: float
    raw_reply: str


@dataclass(frozen=True)
class Measurement:
    sample: MeterReading
    meter_units: str
    meter_range: str
    value_cgs: float
    drift_cgs: float | None
    air_reply: str = ""

    @property
    def value_si(self) -> float:
        return self.value_cgs * CGS_TO_SI

    @classmethod
    def from_readings(
        cls,
        sample: MeterReading,
        settings: MeterSettings,
        meter_units: str,
        meter_range: str,
        final_air: MeterReading | None = None,
    ) -> Measurement:
        # The serial frame contains display digits. The manual gives one CGS
        # digit as 1e-6 and one SI digit as 1e-5 at ×1, both divided by 10 at ×0.1.
        # Normalize to VB6's CGS ×1 before applying its moment factor.
        conversion = float(meter_range) * settings.moment_factor_cgs
        if meter_units == "SI":
            conversion *= 10 / (4 * math.pi)
        value = sample.scaled_value * conversion
        drift = None
        if final_air is not None:
            # Bartington OM0408 §5.5: R0 = 0 after Z, Rcorrected = R1 - Rfinal / 2.
            drift = final_air.scaled_value / 2 * conversion
            value -= drift
        if not math.isfinite(value) or not math.isfinite(value * CGS_TO_SI):
            raise ValueError("The calibrated susceptibility is non-finite.")
        return cls(sample, meter_units, meter_range, value, drift, final_air.raw_reply if final_air else "")


def read_meter(client) -> MeterReading:
    scaled, reply = client.measure_with_reply()
    return MeterReading(datetime.now(timezone.utc), scaled, reply)


class MeasurementCsv:
    fields = (
        "timestamp", "raw_reply", "value", "units", "range", "drift",
        "value_si_m3", "meter_units", "final_air_reply",
    )

    def __init__(self, path: str | Path) -> None:
        self.path = Path(path)
        self._file = self.path.open("w", newline="", encoding="utf-8")
        try:
            self._writer = csv.writer(self._file)
            self._writer.writerow(self.fields)
            self._file.flush()
        except Exception:
            self._file.close()
            raise

    def write(self, reading: Measurement) -> None:
        self._writer.writerow((
            reading.sample.timestamp.isoformat(timespec="milliseconds"),
            reading.sample.raw_reply,
            reading.value_cgs,
            CGS_UNITS,
            reading.meter_range,
            reading.drift_cgs,
            reading.value_si,
            reading.meter_units,
            reading.air_reply,
        ))
        self._file.flush()

    def close(self) -> None:
        self._file.close()
