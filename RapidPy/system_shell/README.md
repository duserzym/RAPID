# RapidPy System Shell

Lightweight launcher that opens converted subsystem apps from one panel.

## Run

```bash
cd RapidPy/system_shell
python -m pip install -r requirements.txt
python main.py
```

## Windows Build

```bat
cd RapidPy\system_shell
build_windows.bat
```

In the Windows pilot, panels run from the same build as System Shell. Their
working directory is the station data folder, normally `%LOCALAPPDATA%\RAPID`.
Set `RAPID_STATION_DATA_DIR` to use another folder.

## Purpose

- Gives operators a single entry point while migration is in progress.
- Bridges standalone subsystem apps toward final integrated automation control.
