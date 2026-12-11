"""VB6 pre-ramp AF temperature gate and verified MCC cooler control."""

from contextlib import contextmanager
import math
import threading
import time

from rapidpy_common.mcc_daq import MccDaq

from .dac import write_verified_bit


def _binding(values):
    if len(values) != 3 or any(type(value) is not int or value < 0 for value in values):
        raise ValueError("AF temperature and cooler require explicit MCC channel mappings.")
    return tuple(values)


class AfThermalProtection:
    def __init__(self, config, *, daq_factory=MccDaq, sleep=time.sleep, notify=None):
        self.config = config
        self.daq_factory = daq_factory
        self.sleep = sleep
        self.notify = notify or (lambda message: None)
        self.boards = {}
        self._cooler_active = False
        self._cooler_pending = None
        self._cooler_lock = threading.RLock()

    def _daq(self, board):
        if board not in self.boards:
            self.boards[board] = self.daq_factory(board)
        return self.boards[board]

    @property
    def cooler_active(self):
        return self._cooler_active

    def wait_before_ramp(self, cancelled=None):
        """Wait at the VB6 one-second cadence with five-degree hysteresis."""
        cfg = self.config
        inputs = [_binding(binding) for binding in cfg.temperature_inputs]
        if not inputs:
            return
        slope, offset, hot = cfg.temperature_slope, cfg.temperature_offset, cfg.temperature_hot
        if not all(map(math.isfinite, (slope, offset, hot))) or slope <= 0 or offset <= 0 or hot <= 5:
            raise ValueError("AF temperature conversion or hot threshold is invalid.")

        def check_cancelled():
            if cancelled is not None and cancelled():
                raise InterruptedError("AF temperature wait cancelled.")

        def read_temperatures():
            check_cancelled()
            temperatures = tuple(self._daq(board).analog_input(channel, voltage_range) * slope - offset
                                 for board, channel, voltage_range in inputs)
            if any(not math.isfinite(value) or abs(offset + value) < 20 for value in temperatures):
                raise RuntimeError(f"Invalid AF temperature sensor reading {temperatures}. Check sensor power and wiring.")
            return temperatures

        temperatures = read_temperatures()
        if max(temperatures) >= hot:
            self.notify(f"AF paused for coil cooling. Sensor readings {temperatures}.")
            limit = float(getattr(cfg, "temperature_max_wait_s", 1800.0))
            waited = 0.0
            while max(temperatures) >= hot - 5:
                if math.isfinite(limit) and limit > 0 and waited >= limit:
                    raise RuntimeError(
                        f"AF coils did not cool below {hot - 5:g} C within {limit:g} s "
                        f"(last readings {temperatures}). Check cooling and the sensors."
                    )
                for _ in range(10):
                    check_cancelled()
                    self.sleep(0.1)
                waited += 1.0
                temperatures = read_temperatures()
            self.notify(f"AF temperature cleared. Sensor readings {temperatures}.")
        check_cancelled()

    def verify_cooler_off(self):
        with self._cooler_lock:
            if self._cooler_active:
                raise RuntimeError("The current AF operation owns the cooler.")
            binding = self._cooler_pending
            if binding is not None:
                board, port, bit = binding
                write_verified_bit(self._daq(board), port, bit, False)
                self._cooler_pending = None

    def recover_cooler(self):
        with self._cooler_lock:
            if self._cooler_pending is None and self.config.cooler_enabled:
                self._cooler_pending = _binding(self.config.cooler_output)
            self.verify_cooler_off()

    @contextmanager
    def cooling(self):
        """Keep the selected MCC bit high for the owning operation."""
        with self._cooler_lock:
            if self._cooler_active or not self.config.cooler_enabled:
                yield
                return
            if self._cooler_pending is not None:
                raise RuntimeError("AF cooler output requires verified safe-off recovery.")
            board, port, bit = _binding(self.config.cooler_output)
            daq = self._daq(board)
            self._cooler_pending = (board, port, bit)
            try:
                write_verified_bit(daq, port, bit, True)
                self._cooler_active = True
                yield
            finally:
                self._cooler_active = False
                self.verify_cooler_off()
