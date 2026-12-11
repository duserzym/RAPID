# Build a standalone target with RAPIDPY_STANDALONE_APP set to its module name.
import os
from pathlib import Path

APPS = {
    "data_viewer": ("RapidPyDataViewer", "data_viewer_icon.ico"),
    "dc_motor_control": ("RapidPyDCMotors", "dc_motor_control_icon.ico"),
    "manual_measurement_harness": ("RapidPyManualMeasurementHarness", "manual_measurement_harness_icon.ico"),
    "sample_prep_queue_builder": ("RapidPySamplePrepQueueBuilder", "sample_prep_queue_builder_icon.ico"),
    "settings_editor": ("RapidPySettingsEditor", "settings_editor_icon.ico"),
    "susceptibility_meter": ("RapidPySusceptibilityMeter", "susceptibility_meter.ico"),
    "system_shell": ("RapidPySystemShell", "system_shell_icon.ico"),
    "usb234_output_test": ("RapidPyUSB234Test", "usb234_output_test.ico"),
    "webcam_viewer": ("RapidPyWebcamViewer", "webcam_viewer_icon.ico"),
}

root = Path(SPECPATH).parent
rapidpy = root / "RapidPy"
module = os.environ["RAPIDPY_STANDALONE_APP"]
name, icon = APPS[module]
app_dir = rapidpy / module
asset_dir = app_dir / "assets"

# Pillow is a PyInstaller build dependency here so the webcam PNG can be
# converted to an embedded Windows icon. Keep the source asset in the payload.
a = Analysis(
    [str(app_dir / "main.py")],
    pathex=[str(app_dir), str(rapidpy), str(rapidpy / "rapid_main"), str(root)],
    datas=[
        (str(asset_dir), "assets"),
        (str(rapidpy / "rapidpy_common" / "assets"), "rapidpy_common/assets"),
    ],
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [],
          name=name, icon=str(asset_dir / icon), console=False, upx=False)
