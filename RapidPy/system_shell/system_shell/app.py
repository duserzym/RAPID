from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from PySide6 import QtWidgets


def _bootstrap_common_imports() -> None:
    root = Path(__file__).resolve().parents[2]
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))


_bootstrap_common_imports()
from rapidpy_common.ui import apply_card_shadow, apply_liquid_glass_theme, apply_window_bounds_guard, set_app_icon  # noqa: E402


class MainWindow(QtWidgets.QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("RapidPy System Shell")
        self.resize(960, 560)
        self.root = Path(__file__).resolve().parents[2]
        self._build_ui()

    def _build_ui(self) -> None:
        root = QtWidgets.QWidget(self)
        self.setCentralWidget(root)
        layout = QtWidgets.QHBoxLayout(root)
        layout.setContentsMargins(16, 16, 16, 16)

        card = QtWidgets.QFrame()
        card.setObjectName("card")
        c = QtWidgets.QVBoxLayout(card)
        c.setContentsMargins(18, 18, 18, 18)

        title = QtWidgets.QLabel("Integrated Operator Shell")
        title.setObjectName("title")
        subtitle = QtWidgets.QLabel("Launch converted subsystem panels with one click")
        subtitle.setObjectName("subtitle")
        c.addWidget(title)
        c.addWidget(subtitle)

        buttons = [
            ("COM Port Mapper", "com_port_mapper", "RapidPyCOMMapper.exe"),
            ("Gaussmeter Control", "gaussmeter_control", "RapidPy_Gaussmeter.exe"),
            ("VRM Logger", "vrm_logger", "RapidPyVRM.exe"),
            ("AF Tuner", "af_tuner", "RapidPyAFTuner.exe"),
            ("AF Clip Test", "af_clip_test", "RapidPyAFClipTest.exe"),
            ("Changer XY", "changer_xy_control", "RapidPyChangerXY.exe"),
            ("Up/Down", "updown_control", "RapidPyUpDown.exe"),
            ("DC Motor Control", "dc_motor_control", "RapidPyDCMotors.exe"),
        ]
        for label, app, exe in buttons:
            btn = QtWidgets.QPushButton(label)
            btn.setObjectName("accent")
            btn.clicked.connect(lambda _checked=False, app=app, exe=exe: self._launch(app, exe))
            c.addWidget(btn)

        self.console = QtWidgets.QPlainTextEdit()
        self.console.setReadOnly(True)
        self.console.setObjectName("console")
        c.addWidget(self.console, stretch=1)

        layout.addWidget(card)
        apply_card_shadow(card)

    def _launch(self, app: str, exe: str) -> None:
        if getattr(sys, "frozen", False):
            shell_dir = Path(sys.executable).parent
            target = shell_dir.parent / app / exe
            if not target.is_file():
                target = shell_dir / exe
            command = [str(target)]
        else:
            target = self.root / app / "main.py"
            command = [sys.executable, str(target)]

        if not target.is_file():
            self.console.appendPlainText(f"Missing app entrypoint: {target}")
            return

        subprocess.Popen(command, cwd=str(target.parent))
        self.console.appendPlainText(f"Launched: {target}")


def main() -> int:
    app = QtWidgets.QApplication(sys.argv)
    apply_window_bounds_guard(app)
    apply_liquid_glass_theme(app)
    assets_dir = Path(__file__).resolve().parent.parent / "assets"
    set_app_icon(app, "system_shell_icon.png", assets_dir)
    window = MainWindow()
    set_app_icon(window, "system_shell_icon.png", assets_dir)
    window.show()
    return app.exec()
