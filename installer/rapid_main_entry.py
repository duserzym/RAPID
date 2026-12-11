"""Dispatch the entry points that share the portable runtime."""
from pathlib import Path
import sys

if __name__ == "__main__":
    from multiprocessing import freeze_support

    freeze_support()
    if Path(sys.executable).stem.lower() == "rapidpyusb234test":
        from usb234_output_test.app import main
    else:
        from rapid_main.__main__ import console_main as main
    raise SystemExit(main())
