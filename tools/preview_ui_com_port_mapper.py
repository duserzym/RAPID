"""Render offscreen-hidden native UI previews of com_port_mapper without hardware."""
from __future__ import annotations

import ctypes
import faulthandler

faulthandler.enable()
ctypes.windll.kernel32.SetErrorMode(0x8003)

import sys
from pathlib import Path
from unittest.mock import patch

REPO_ROOT = Path(__file__).resolve().parents[1]
RAPIDPY_ROOT = REPO_ROOT / "RapidPy"
for candidate in (REPO_ROOT, RAPIDPY_ROOT, RAPIDPY_ROOT / "com_port_mapper"):
    text = str(candidate)
    if text not in sys.path:
        sys.path.insert(0, text)

from PySide6 import QtCore, QtWidgets

from com_port_mapper import app as mapper_app
from com_port_mapper.probe import PortProbeResult
from rapidpy_common.glass import apply_glassmorphism_theme
from rapidpy_common.ui import set_app_icon


OUT_DIR = REPO_ROOT / "build" / "ui_preview" / "com_port_mapper"
SIZES: tuple[tuple[str, int, int], ...] = (
    ("1280x800", 1280, 800),
    ("1920x1080", 1920, 1080),
)


def _sample_results() -> tuple[PortProbeResult, ...]:
    return (
        PortProbeResult(
            port="COM4",
            description="SUNIX PCI Serial Port",
            manufacturer="SUNIX",
            hwid="PCI\\VEN_1FD4&DEV_1999&SUBSYS_00011FD4",
            location="PCI bus 3, device 0, function 0",
            adapter_family="Enhanced / PCI serial",
            detected_device="Quicksilver motor controller",
            confidence="High",
            protocol="57600,N,8,2",
            notes="Motor protocol responded on address(es): 16. VB6 defaults these motor controller addresses to 16 unless changed in settings.",
            raw_response="@16 20 -> * 16 0000 0000",
        ),
        PortProbeResult(
            port="COM5",
            description="SUNIX PCI Serial Port",
            manufacturer="SUNIX",
            hwid="PCI\\VEN_1FD4&DEV_1999&SUBSYS_00011FD4",
            location="PCI bus 3, device 0, function 1",
            adapter_family="Enhanced / PCI serial",
            detected_device="Quicksilver motor controller",
            confidence="High",
            protocol="57600,N,8,2",
            notes="Motor protocol responded on address(es): 16.",
            raw_response="@16 20 -> * 16 0000 0000",
        ),
        PortProbeResult(
            port="COM8",
            description="USB Serial Port (COM8)",
            manufacturer="FTDI",
            hwid="USB\\VID_0403&PID_6001&REV_0600",
            location="Port_#0003.Hub_#0002",
            adapter_family="Other serial",
            detected_device="Port busy",
            confidence="Blocked",
            protocol="",
            notes="The port is already open in another process, so the mapper could not probe it.",
            raw_response="PermissionError(13, 'Access is denied.', None, 5)",
        ),
        PortProbeResult(
            port="COM10",
            description="SUNIX PCI Serial Port",
            manufacturer="SUNIX",
            hwid="PCI\\VEN_1FD4&DEV_1999&SUBSYS_00011FD4",
            location="PCI bus 3, device 0, function 4",
            adapter_family="Enhanced / PCI serial",
            detected_device="SQUID magnetometer",
            confidence="High",
            protocol="1200,N,8,1",
            notes="Returned valid numeric SQUID count/data values for the X axis.",
            raw_response="XSC -> 0.00 | XSD -> 1.42e-05",
        ),
        PortProbeResult(
            port="COM12",
            description="USB-SERIAL CH340",
            manufacturer="wch.cn",
            hwid="USB\\VID_1A86&PID_7523",
            location="Port_#0006.Hub_#0001",
            adapter_family="Other serial",
            detected_device="Unidentified",
            confidence="Low",
            protocol="",
            notes="No RAPID protocol match found during the safe probe sweep.",
            raw_response="",
        ),
    )


def capture_previews() -> list[Path]:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(["com_port_mapper_preview"])
    apply_glassmorphism_theme(app)
    assets_dir = RAPIDPY_ROOT / "com_port_mapper" / "assets"
    set_app_icon(app, "com_port_mapper_icon.png", assets_dir)

    saved: list[Path] = []
    with (
        patch.object(mapper_app.MainWindow, "start_sweep", new=lambda self: None),
        patch.object(
            mapper_app,
            "gaussmeter_driver_status",
            new=lambda: (False, "gm0.dll not installed (preview mode)"),
        ),
    ):
        win = mapper_app.MainWindow()
        try:
            set_app_icon(win, "com_port_mapper_icon.png", assets_dir)
            win.setAttribute(QtCore.Qt.WidgetAttribute.WA_DontShowOnScreen, True)
            win.setMaximumSize(QtCore.QSize(16777215, 16777215))

            for result in _sample_results():
                win._append_result(result)
            win._set_status("Sweep complete. 3 high-confidence match(es).", level="warning")
            win.console.appendPlainText(win.status_label.text())
            win.table.selectRow(0)
            win._update_details()

            win.show()
            app.processEvents()
            app.processEvents()

            for label, width, height in SIZES:
                win.setMaximumSize(QtCore.QSize(16777215, 16777215))
                win.resize(width, height)
                app.processEvents()
                win.resize(width, height)
                app.processEvents()

                out_path = OUT_DIR / f"com_port_mapper_{label}.png"
                pixmap = win.grab()
                if not pixmap.save(str(out_path)):
                    raise RuntimeError(f"Failed to save preview: {out_path}")
                saved.append(out_path)
                print(f"Saved {out_path} ({pixmap.width()}x{pixmap.height()})")
        finally:
            win.close()
            app.processEvents()

    return saved


if __name__ == "__main__":
    capture_previews()
