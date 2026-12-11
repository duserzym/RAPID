"""Block RapidPy hardware entry points for the lifetime of a test process."""

from dataclasses import asdict, dataclass
import importlib
import json
import ntpath
import os
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory


class HardwareAccessBlocked(RuntimeError):
    """A regression test attempted to access real hardware."""


@dataclass(frozen=True)
class BlockedAttempt:
    test: str
    operation: str
    target: str

    def __str__(self):
        return f"{self.test}: {self.operation} ({self.target})"


_VENDOR_PACKAGES = {"adwin", "mcculw", "uldaq"}
_DRIVER_NAME = re.compile(
    r"(?:lib)?adwin.*|"
    r"(?:cbw(?:32|64)|libuldaq|gm0|usb5100|visa(?:32|64)?)(?:\.dll|\.so(?:\.\d+)*|\.dylib)?"
)
_DRIVER_LOADERS = {
    ("adwin_comms.app", "_probe_adwin_device_numbers"),
    ("com_port_mapper.app", "MainWindow._check_adwin"),
    ("rapidpy_common.adwin_af", "_AdwinDll.__init__"),
    ("rapidpy_common.gaussmeter", "_GaussmeterDriver.__init__"),
    ("rapidpy_common.mcc_daq", "MccDaq.__init__"),
}
_HARDWARE_HELPERS = {"gm0_probe", "gm0_probe.exe", "usb5100_probe", "usb5100_probe.exe"}
_GUARD_SCRIPT = Path(__file__).resolve()
_PYTHON_NAME = re.compile(r"(?:pythonw?(?:\d+(?:\.\d+)*)?|py)(?:\.exe)?")
_installed = None


def _stack():
    frame = sys._getframe(1)
    while frame is not None:
        yield frame
        frame = frame.f_back


class HardwareGuard:
    def __init__(self):
        self.attempts = []
        self.active_test = None
        self.attempt_log = None
        # Retain replaced Shiboken Qt types so C++ type-resolver tables never
        # point at freed PyTypeObjects when an app-level eventFilter runs.
        self._retained_qt_types = []

    def test_name(self):
        if self.active_test:
            return self.active_test
        for frame in _stack():
            module = frame.f_globals.get("__name__", "")
            if module.rsplit(".", 1)[-1].startswith("test_") and module != "test_rapid_main":
                owner = frame.f_locals.get("cls")
                if isinstance(owner, type):
                    return f"{module}.{owner.__qualname__}.{frame.f_code.co_name}"
                return f"{module}.{frame.f_code.co_name}"
        return "outside a test (discovery, worker, or teardown)"

    def block(self, operation, target):
        attempt = BlockedAttempt(self.test_name(), operation, str(target))
        self.record(attempt)
        message = f"Hardware access blocked in {attempt}"
        print(message, file=sys.stderr, flush=True)
        raise HardwareAccessBlocked(message)

    def record(self, attempt):
        self.attempts.append(attempt)
        if self.attempt_log is not None:
            with self.attempt_log.open("a", encoding="utf-8") as log:
                print(json.dumps(asdict(attempt)), file=log)

    def find_spec(self, fullname, path=None, target=None):
        # Vendor packages may load their driver during import. Injected modules
        # in sys.modules (such as test fakes) do not invoke import finders.
        if fullname.split(".", 1)[0].casefold() in _VENDOR_PACKAGES:
            self.block("hardware driver import", fullname)
        return None

    def audit(self, event, args):
        if event == "ctypes.dlopen" and args[0] is not None:
            name = ntpath.basename(os.fsdecode(args[0])).rstrip(" .").casefold()
            if _DRIVER_NAME.fullmatch(name) or any(
                (frame.f_globals.get("__name__"), frame.f_code.co_qualname) in _DRIVER_LOADERS
                for frame in _stack()
            ):
                self.block("ctypes driver load", args[0])

    def guard_subprocesses(self):
        original_init = subprocess.Popen.__init__

        def popen_init(process, args, *options, **kwargs):
            if isinstance(args, (str, bytes, os.PathLike)):
                command = re.match(r'^\s*(?:"([^"]+)"|(\S+))', os.fsdecode(args))
                argv = [next(group for group in command.groups() if group)] if command else []
            else:
                argv = args
            executable = kwargs.get("executable") or (argv[0] if argv else "")
            name = ntpath.basename(os.fsdecode(executable)).casefold()
            if name in _HARDWARE_HELPERS or any(
                frame.f_globals.get("__name__") == "rapidpy_common.gaussmeter"
                and frame.f_code.co_name == "_run_fwbell_helper" for frame in _stack()
            ):
                self.block("gaussmeter helper launch", executable)
            if _PYTHON_NAME.fullmatch(name) and not (
                len(argv) > 1 and argv[0] == sys.executable and argv[1] == str(_GUARD_SCRIPT)
                and not kwargs.get("shell") and not kwargs.get("executable")
            ):
                self.block("unguarded Python subprocess", executable)
            original_init(process, args, *options, **kwargs)

        subprocess.Popen.__init__ = popen_init

    def guard_serial(self):
        import serial
        from serial.tools import list_ports
        from serial.urlhandler import protocol_loop

        original_init = serial.Serial.__init__

        def serial_init(connection, port=None, *args, **kwargs):
            if port is not None:
                self.block("serial.Serial", port)
            original_init(connection, port, *args, **kwargs)

        def serial_open(connection):
            self.block("serial.Serial.open", connection.port)

        def serial_for_url(url, *args, **kwargs):
            # Only the built-in memory transport is trusted. Handlers such as
            # socket://, rfc2217://, and hwgrep:// reach real devices.
            if not isinstance(url, str) or not url.lower().startswith("loop://"):
                self.block("serial.serial_for_url", url)
            do_open = not kwargs.pop("do_not_open", False)
            connection = protocol_loop.Serial(None, *args, **kwargs)
            connection.port = url
            if do_open:
                connection.open()
            return connection

        def no_ports(*args, **kwargs):
            return []

        serial.Serial.__init__ = serial_init
        serial.Serial.open = serial_open
        serial.serial_for_url = serial_for_url
        sys.modules[list_ports.comports.__module__].comports = no_ports
        list_ports.comports = no_ports

    def guard_camera(self):
        from PySide6 import QtCore, QtMultimedia

        guard = self

        class BlockedCamera(QtMultimedia.QCamera):
            def __init__(self, *args, **kwargs):
                guard.block("Qt QCamera", args[0] if args else "default camera")

        class NoMediaDevices(QtCore.QObject):
            videoInputsChanged = QtCore.Signal()

            @staticmethod
            def videoInputs():
                return []

            @staticmethod
            def defaultVideoInput():
                return QtMultimedia.QCameraDevice()

        class GuardedMediaPlayer(QtMultimedia.QMediaPlayer):
            def setSource(self, source):
                url = QtCore.QUrl(source)
                if not url.isEmpty() and not url.isLocalFile() and url.scheme() not in {"", "qrc"}:
                    url.setUserInfo("")
                    url.setQuery("")
                    guard.block("Qt camera stream", url.toDisplayString())
                super().setSource(source)

        self._retained_qt_types.extend((
            QtMultimedia.QCamera,
            QtMultimedia.QMediaDevices,
            QtMultimedia.QMediaPlayer,
        ))
        QtMultimedia.QCamera = BlockedCamera
        QtMultimedia.QMediaDevices = NoMediaDevices
        QtMultimedia.QMediaPlayer = GuardedMediaPlayer

    def guard_printer(self):
        from PySide6 import QtPrintSupport

        guard = self

        class BlockedPrinter(QtPrintSupport.QPrinter):
            def __init__(self, *args, **kwargs):
                guard.block("Qt QPrinter", "native printer backend")

        self._retained_qt_types.append(QtPrintSupport.QPrinter)
        QtPrintSupport.QPrinter = BlockedPrinter

    def guard_optional_drivers(self):
        cv2 = _optional_import("cv2")
        if cv2 is not None:
            def video_capture(*args, **kwargs):
                self.block("cv2.VideoCapture", args[0] if args else kwargs or "default capture")

            cv2.VideoCapture = video_capture

        pyvisa = _optional_import("pyvisa")
        if pyvisa is not None:
            def resource_manager(cls, *args, **kwargs):
                self.block("pyvisa.ResourceManager", args[0] if args else kwargs or "default VISA backend")

            def open_resource(manager, resource_name, *args, **kwargs):
                self.block("pyvisa resource open", resource_name)

            pyvisa.ResourceManager.__new__ = staticmethod(resource_manager)
            pyvisa.ResourceManager.open_resource = open_resource
            pyvisa.ResourceManager.open_bare_resource = open_resource


def _optional_import(name):
    try:
        return importlib.import_module(name)
    except ModuleNotFoundError as exc:
        if exc.name != name:
            raise
        return None


def install():
    """Install before discovery, including before importing any test module."""
    global _installed
    if _installed is None:
        guard = HardwareGuard()
        sys.addaudithook(guard.audit)
        sys.meta_path.insert(0, guard)
        guard.guard_serial()
        guard.guard_camera()
        guard.guard_printer()
        guard.guard_optional_drivers()
        guard.guard_subprocesses()
        _installed = guard
    return _installed


def run_guarded_python(arguments, **kwargs):
    """Run a test's Python child with the same guards, even across os._exit()."""
    with TemporaryDirectory(prefix="rapidpy-child-guard-") as directory:
        log = Path(directory) / "attempts.jsonl"
        test = _installed.test_name() if _installed is not None else "test subprocess"
        try:
            return subprocess.run([sys.executable, str(_GUARD_SCRIPT), str(log), test, *arguments], **kwargs)
        finally:
            if log.is_file():
                attempts = [BlockedAttempt(**json.loads(line))
                            for line in log.read_text(encoding="utf-8").splitlines()]
                if _installed is not None:
                    for attempt in attempts:
                        _installed.record(attempt)
                else:
                    raise HardwareAccessBlocked("\n".join(map(str, attempts)))


def _run_child():
    import runpy

    _, log, test, mode, target, *arguments = sys.argv
    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    guard = install()
    guard.active_test = test
    guard.attempt_log = Path(log)
    if mode == "-c":
        sys.path[0] = ""
        sys.argv = ["-c", *arguments]
        exec(target, {"__name__": "__main__"})
    elif mode == "-m":
        sys.path[0] = os.getcwd()
        sys.argv = [target, *arguments]
        runpy.run_module(target, run_name="__main__", alter_sys=True)
    else:
        raise ValueError(f"Unsupported test subprocess mode {mode!r}")


if __name__ == "__main__":
    if sys.platform == "win32":
        import ctypes

        ctypes.windll.kernel32.SetErrorMode(0x8003)
    # Tests in the child can import this module to use the already-installed guard.
    sys.modules["hardware_guard"] = sys.modules[__name__]
    _run_child()
