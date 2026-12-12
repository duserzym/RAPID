# RapidPy AF Tuner

Python subsystem app modeled after `VB6/frmAFTuner.frm`.

## Focus

- Axial and transverse coil tuning workflows
- Old/new resonance frequency and max voltage fields
- Separate `Apply` and `Save` behavior matching VB6 panel expectations
- ADWIN-backed auto-tune sweep (frequency scan + best-peak selection)
- Board-timed dense firing capture for clip / waveform inspection
- Lightweight dual-plot panel for waveform and sweep response review
- Runtime-configurable ADWIN board/process parameters
- The hardware panel shows the shared station relay roles, words and confirmation. Use **Edit wiring...** to propose changes offline. Confirm in [Relay Wiring Setup](../../docs/adwin-comms-user-manual.md#relay-wiring-setup) on the Windows ADwin station before firing or auto-tuning.
- Coil-specific max ramp/monitor limits fed directly into ADWIN `FPAR` settings
- Website-style AF tuner icon generated from `tools/generate_icon.py`

For RAPID main station INI files, set `AFAxialRelayMask=3` and `AFTransRelayMask=5` in `[Channels]`. The Settings Editor carries these decimal keys through JSON export and import. AF Tuner requires its hardware panel masks to match the RAPID main station settings before arming.

## Run

```bash
cd RapidPy/af_tuner
python -m pip install -r requirements.txt
python main.py
```

## Windows Build

```bat
cd RapidPy\af_tuner
build_windows.bat
```

Notes:

- Uses shared styling from `RapidPy/rapidpy_common/ui.py`
- Stores values in `~/.rapidpy_af_tuner.json`
- Stores backend settings in `~/.rapidpy_af_backend.json`
- Stores sweep settings in `~/.rapidpy_af_autotune.json`
- Stores dense capture settings in `~/.rapidpy_af_clip_capture.json`
- Requires Windows with `adwin32.dll` available on `PATH` for live auto-tune execution
- Uses `VB6/ADwin/sineout.T91` for both tuning sweeps and dense waveform capture
- Applies AF relay switching on coil selection and before ADwin capture starts
