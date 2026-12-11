"""Minimal hooks for manual readings and a verified turning zero."""

from dataclasses import replace
from queue import Empty, Queue

from PySide6 import QtCore, QtWidgets

from ..panels.transverse_scan import TransverseScanDialog
from ..transverse import plan_transverse_scan
from ..transverse_manual import TypedPeakMeter, zero_at_measured_peak


class LegacyTransverseScanDialog(TransverseScanDialog):
    reading_requested = QtCore.Signal(str, object)

    def __init__(self, parent, station, acquire, *, manual, zero, admit_firing=None):
        self.manual = manual
        self.zero = zero
        super().__init__(parent, station, acquire, simulated=False, admit_firing=admit_firing)
        if self.manual:
            self.port.hide()
            self.reading_requested.connect(self._prompt_reading)
        if self.zero:
            self.apply_button.setText("Set Encoder Zero at Best Angle")

    def _start(self):
        if not self.manual:
            return super()._start()
        try:
            plan = replace(plan_transverse_scan(
                self.start_angle.value(), self.end_angle.value(), self.pitch.value(), self.field.value(), 1,
            ), meter_port=0)
        except ValueError as exc:
            self.message.setText(str(exc))
            return
        self.result = None
        self.table.setRowCount(0)
        self.evidence.clear()
        self._launch("scan", lambda **options: self._scan_typed(plan, **options))

    def _scan_typed(self, plan, **options):
        original = self.station.meter_factory
        self.station.meter_factory = lambda **_settings: TypedPeakMeter(
            self._request_reading, cancelled=options["cancelled"],
            low_field_check=lambda: self.station._field_off([]),
        )
        try:
            return self.station.scan(plan, **options)
        finally:
            self.station.meter_factory = original

    def _request_reading(self, phase, cancelled):
        result = Queue(maxsize=1)
        self.reading_requested.emit(phase, result)
        while not cancelled():
            try:
                return result.get(timeout=0.1)
            except Empty:
                continue
        return None

    @QtCore.Slot(str, object)
    def _prompt_reading(self, phase, result):
        if not self.active or self.worker.cancel.is_set():
            return
        if phase == "baseline":
            prompt = "Reset the meter in DC Peak mode and enter its baseline in mT."
        else:
            prompt = "Enter the positive DC Peak reading in mT."
        value, accepted = QtWidgets.QInputDialog.getDouble(
            self, "Typed Gaussmeter Reading", prompt, 0.0, -10000 if phase == "baseline" else 0.000001, 10000, 6)
        result.put_nowait(value if accepted else None)

    def _apply(self):
        if not self.zero:
            return super()._apply()
        if QtWidgets.QMessageBox.question(
            self, "Relabel Turning Encoder", "Move to the accepted peak and relabel the turning encoder zero?",
        ) != QtWidgets.QMessageBox.StandardButton.Yes:
            return
        result = self.result
        self.result = None
        self._launch("apply", lambda **options: zero_at_measured_peak(self.station, result, **options))
