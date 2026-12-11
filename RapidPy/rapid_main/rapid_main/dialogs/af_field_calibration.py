"""Review an automatically measured AF field curve before using it."""

from functools import partial
import re

from PySide6 import QtCore, QtWidgets

from ..panels.transverse_scan import _ScanThread
from ..transverse_scan import calibration_drive_points


class AfFieldCalibrationDialog(QtWidgets.QDialog):
    def __init__(self, parent, station, *, simulated, admit_firing=None):
        super().__init__(parent)
        self.setWindowTitle("AF Field Calibration")
        self.resize(550, 450)
        self.station = station
        self.simulated = simulated
        self._admit_firing = admit_firing
        self.worker = None
        self.result = None
        self._phase = "setup"
        self._point = 0
        layout = QtWidgets.QVBoxLayout(self)
        instructions = QtWidgets.QLabel(
            "No-Communication practice. Simulated points cannot become a station calibration."
            if simulated else
            "Connect a 908A in USB serial mode. Mount the aligned probe at the AF coil center. "
            "Use a fixed meter range that covers the expected peak, and stay clear during the sweep."
        )
        instructions.setWordWrap(True)
        layout.addWidget(instructions)
        form = QtWidgets.QFormLayout()
        layout.addLayout(form)
        self.coil = QtWidgets.QComboBox()
        self.coil.addItem("Axial (Z)", "axial")
        self.coil.addItem("Transverse", "transverse")
        form.addRow("Coil", self.coil)
        self.port = QtWidgets.QSpinBox()
        self.port.setRange(0, 256)
        self.port.setPrefix("COM")
        self.port.setSpecialValueText("Select port")
        if not simulated:
            form.addRow("908A USB serial port", self.port)
        self.minimum = self._voltage(form, "First drive voltage", .1 if simulated else 0.)
        self.maximum = self._voltage(form, "Last drive voltage", .5 if simulated else 0.)
        self.count = QtWidgets.QSpinBox()
        self.count.setRange(3, 12)
        self.count.setValue(5)
        form.addRow("Calibration points", self.count)
        self.confirm = QtWidgets.QCheckBox("Probe secured, cooling active, and drive range cleared for this coil")
        if not simulated:
            layout.addWidget(self.confirm)
        self.table = QtWidgets.QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(("Drive (V)", "Monitor peak (V)", "Field peak (mT)"))
        self.table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeMode.Stretch)
        self.table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        layout.addWidget(self.table, 1)
        self.message = QtWidgets.QLabel()
        self.message.setWordWrap(True)
        self.message.setTextInteractionFlags(QtCore.Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(self.message)
        buttons = QtWidgets.QHBoxLayout()
        self.start = QtWidgets.QPushButton("Start sweep", clicked=self._start)
        self.stop = QtWidgets.QPushButton("Stop sweep", clicked=self._stop)
        self.recover = QtWidgets.QPushButton("Verify safe state", clicked=self._recover)
        self.use = QtWidgets.QPushButton("Use curve and close RAPID", clicked=self.accept)
        self.close_button = QtWidgets.QPushButton("Close", clicked=self.reject)
        for button in (self.start, self.stop, self.recover, self.use, self.close_button):
            button.setAutoDefault(False)
            buttons.addWidget(button)
        layout.addLayout(buttons)
        self._inputs = (self.coil, self.port, self.minimum, self.maximum, self.count, self.confirm)
        self.confirm.toggled.connect(self._refresh)
        for field in (self.port, self.minimum, self.maximum, self.count):
            field.valueChanged.connect(self._invalidate)
        self.coil.currentIndexChanged.connect(self._invalidate)
        self._refresh()

    @staticmethod
    def _voltage(form, label, default):
        field = QtWidgets.QDoubleSpinBox()
        field.setDecimals(3)
        field.setRange(0., 10.)
        field.setSuffix(" V")
        field.setValue(default)
        form.addRow(label, field)
        return field

    def _invalidate(self):
        self.confirm.setChecked(False)
        self.result = None
        self._phase = "setup"
        self._point = 0
        self.table.setRowCount(0)
        self._refresh()

    def _refresh(self):
        active = self.worker is not None
        pending = False
        if not active:
            try:
                pending = self.station.pending_recovery()
            except Exception as exc:
                pending = True
                self.message.setText(str(exc))
        self.start.setEnabled(not active and not pending and (self.simulated or self.confirm.isChecked()))
        self.stop.setEnabled(active)
        self.recover.setEnabled(not active and pending)
        self.use.setEnabled(not active and not pending and self.result is not None and not self.simulated)
        for field in self._inputs:
            field.setEnabled(not active and not pending)

    def _start(self):
        inputs = (self.coil.currentData(), self.minimum.value(), self.maximum.value(), self.count.value())
        try:
            calibration_drive_points(*inputs)
            if not self.simulated and self.port.value() == 0:
                raise ValueError("Select the gaussmeter's USB serial port.")
            if self._admit_firing is not None:
                self._admit_firing(inputs[0])
        except ValueError as exc:
            self.message.setText(str(exc))
            return
        self.result = None
        self.table.setRowCount(0)
        self._run(partial(self.station.calibrate, *inputs, self.port.value()), "sweeping")

    def _run(self, operation, phase):
        self._phase = phase
        self._point = 0
        self.worker = _ScanThread(operation, self)
        self.worker.progress.connect(self._progress)
        self.worker.finished.connect(self._finished)
        self._refresh()
        self.worker.start()

    def _progress(self, message):
        self.message.setText(message)
        match = re.match(r"(?:Reading|Simulating point) (\d+) of \d+", message)
        if match:
            self._point = int(match[1])

    def companion_status(self):
        return {"coil": self.coil.currentData(), "state": self._phase, "simulated": self.simulated,
                "point": self._point, "total": self.count.value(),
                "points": self.result.points if self.result is not None else ()}

    def _finished(self):
        worker, self.worker = self.worker, None
        try:
            self.result = worker.output
            if worker.error:
                self._phase = "error"
                self.message.setText(worker.error)
            elif self.result is None:
                self._phase = "verified"
                self.message.setText("Safe state verified.")
            else:
                self._phase = "review"
                self._point = len(self.result.points)
                self.table.setRowCount(len(self.result.points))
                for row, point in enumerate(self.result.points):
                    for column, value in enumerate(point):
                        self.table.setItem(row, column, QtWidgets.QTableWidgetItem(f"{value:.6g}"))
                if self.simulated:
                    self.message.setText("Simulated sweep complete.")
                else:
                    self.message.setText(f"Sweep complete. Review the measured curve. Evidence: {self.result.evidence_path}")
        finally:
            worker.deleteLater()
            self._refresh()

    def _stop(self):
        if self.worker is not None:
            self.worker.cancel.set()
            self._phase = "stopping"
            self.stop.setEnabled(False)
            self.message.setText("Stopping and verifying the field is off…")

    def _recover(self):
        self.result = None
        self._run(self.station.recover, "recovering")

    def reject(self):
        if self.worker is not None:
            self._stop()
            return
        super().reject()

    def accept(self):
        if self.use.isEnabled():
            super().accept()

    def closeEvent(self, event):
        if self.worker is not None:
            self._stop()
            event.ignore()
            return
        super().closeEvent(event)
