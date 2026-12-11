"""Source and PyInstaller entry point."""
from multiprocessing import freeze_support
from pathlib import Path
import sys

rapidpy_root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(rapidpy_root / "rapid_main"))
sys.path.insert(0, str(rapidpy_root))

from susceptibility_meter.app import main

if __name__ == "__main__":
    freeze_support()
    raise SystemExit(main())
