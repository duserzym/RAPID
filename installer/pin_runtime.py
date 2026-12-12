"""Resolve the station junction before Qt hooks, lazy imports and child launches."""
import os
import sys


def pin_runtime():
    # Resolve current exactly once. Even the next path lookup may see a new build.
    original = os.path.dirname(sys.executable)
    sys.executable = os.path.realpath(sys.executable, strict=True)
    sys._base_executable = sys.executable
    version = os.path.dirname(sys.executable)
    runtime = os.path.join(version, "_internal")
    # Keep an ordinary file open in this exact version for the installer's
    # exclusive-open probe, even while this process is idle.
    sys._rapidpy_version_handle = open(os.path.join(runtime, "launchers.json"), "rb")

    def pinned(path):
        normalized = os.path.normcase(path)
        for source, target in ((sys._MEIPASS, runtime), (original, version)):
            if normalized == os.path.normcase(source):
                return target
            if normalized.startswith(os.path.normcase(source + os.sep)):
                return os.path.join(target, path[len(source) + 1:])
        return path

    sys.path[:] = [pinned(path) for path in sys.path]
    sys._MEIPASS = sys._stdlib_dir = runtime
    sys.prefix = sys.exec_prefix = sys.base_prefix = sys.base_exec_prefix = runtime
    import ctypes
    if not ctypes.windll.kernel32.SetDllDirectoryW(runtime):
        raise ctypes.WinError()


pin_runtime()
