"""Resolve the station junction before Qt hooks, lazy imports and child launches."""
import os
import sys


def pin_runtime():
    old = sys._MEIPASS
    runtime = os.path.realpath(old)
    # Keep an ordinary file open in this exact version for the installer's
    # exclusive-open probe, even while this process is idle.
    sys._rapidpy_version_handle = open(os.path.join(runtime, "launchers.json"), "rb")
    if runtime == old:
        return
    sys._MEIPASS = runtime
    sys.executable = os.path.join(os.path.dirname(runtime), os.path.basename(sys.executable))
    sys.prefix = sys.exec_prefix = sys.base_prefix = sys.base_exec_prefix = runtime
    sys.path[:] = [os.path.realpath(path) for path in sys.path]
    import ctypes
    if not ctypes.windll.kernel32.SetDllDirectoryW(runtime):
        raise ctypes.WinError()


pin_runtime()
