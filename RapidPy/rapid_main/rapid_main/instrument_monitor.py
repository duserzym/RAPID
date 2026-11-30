"""Read-only telemetry shared by the instrument view and the baseline writer."""

from dataclasses import dataclass
from datetime import datetime, timezone
import csv
import math
from pathlib import Path
from queue import Empty, Full, Queue
from threading import Event, Lock, Thread
import time


@dataclass(frozen=True, slots=True)
class SensorSample:
    timestamp: str
    source: str
    simulated: bool
    volts: tuple[float, float, float] | None
    moment_emu: tuple[float, float, float] | None


class BaselineLog:
    """Write every received sample off the acquisition and GUI threads."""

    def __init__(self, path: Path):
        self.path = path
        self._rows = Queue(maxsize=4096)
        self._stop = Event()
        self.error = ""
        self.count = 0
        self.thread = Thread(target=self._write, name="rapid-baseline-log", daemon=True)
        self.thread.start()

    def submit(self, sample):
        if self._stop.is_set():
            return
        try:
            self._rows.put_nowait(sample)
        except Full:
            self.error = "Recording overrun. The CSV contains only the samples received before the overrun."
            self.stop()

    def stop(self):
        self._stop.set()

    @property
    def stopping(self):
        return self._stop.is_set()

    def _write(self):
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            with self.path.open("x", newline="", encoding="utf-8") as stream:
                writer = csv.writer(stream)
                writer.writerow(("timestamp_utc", "source", "simulated", "x_dvm_v", "y_dvm_v", "z_dvm_v",
                                 "x_emu", "y_emu", "z_emu"))
                stream.flush()
                while True:
                    try:
                        sample = self._rows.get(timeout=0.2)
                    except Empty:
                        if self._stop.is_set():
                            break
                        continue
                    writer.writerow((sample.timestamp, sample.source, sample.simulated,
                                     *(sample.volts or ("",) * 3), *(sample.moment_emu or ("",) * 3)))
                    self.count += 1
                    if self._rows.empty():
                        stream.flush()
        except OSError as exc:
            self.error = str(exc)
            self.stop()


class InstrumentMonitor:
    def __init__(self):
        self._lock = Lock()
        self._points = {}
        self._sample = None
        self.recording = None
        self.idle_error = ""
        self._simulated_scales = None

    def reset(self, calibration):
        gains = (calibration.cal_x, calibration.cal_y, calibration.cal_z)
        scales = tuple(gain * calibration.range_factor for gain in gains)
        with self._lock:
            self._points.clear()
            self._sample = None
            self.idle_error = ""
            self._simulated_scales = scales if all(math.isfinite(value) and value != 0 for value in scales) else None

    def simulated_reading(self, source, moment):
        scales = self._simulated_scales
        volts = tuple(-value / scale for value, scale in zip(moment, scales)) if scales else None
        self.publish(source, simulated=True, volts=volts, moment=moment)

    def snapshot(self):
        with self._lock:
            return self._sample, dict(self._points)

    def position(self, axis, _time, counts):
        with self._lock:
            self._points[axis.name] = counts

    def observation(self, observation, range_factor, *, simulated=False):
        self.publish(observation.role, simulated=simulated, timestamp=observation.completed_iso,
                     volts=tuple(axis.dvm for axis in observation.axes),
                     moment=tuple(component * range_factor for component in observation.calibrated_vector))

    def publish(self, source, *, simulated, volts=None, moment=None, timestamp=None):
        if ((volts is not None and not all(math.isfinite(value) for value in volts))
                or (moment is not None and not all(math.isfinite(value) for value in moment))):
            return
        sample = SensorSample(timestamp or datetime.now(timezone.utc).isoformat(), source, simulated, volts, moment)
        with self._lock:
            self._sample = (time.monotonic(), sample)
            if self.recording is not None:
                self.recording.submit(sample)

    def record(self, path):
        with self._lock:
            self.recording = BaselineLog(path)
            return self.recording
