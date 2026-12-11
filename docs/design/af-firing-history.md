# AF firing history and readback guard

## Capture and timing

Each ADwin process start is one firing. This includes individual coil passes of AF, AFZ, AFMAX, anisotropy AF, ARM's AC portion and RRM, plus scan and sweep points. ARM and RRM bias outputs have independent safety handling.

| Route | Evidence |
| --- | --- |
| Main-app treatments and transverse scans, AF Tuner auto-tune | After phase 7 and the existing output-settling delays, read monitor ADC counts from Data_31 and commanded DAC counts from Data_32 before clearing the process. Optional read failures warn and preserve the firing result. |
| Main AF Field Calibration | Fixed-drive mode 3. Keep both arrays and the independent FW Bell 908A peak. A complete ADC read is required to accept a calibration candidate. |
| Clean Coils | Keep ramp settings and firmware peaks. Commissioning also keeps ADC and DAC arrays when analysis (mode 2) is enabled. The shipped mode 1 process exposes peak registers and stores no arrays. |
| AF Tuner waveform capture and AF Clip Test | Keep both buffers already transferred for the diagnostic. |
| ADwin Comms sine loopback | With coil relays off and the DAC wired to the ADC as described in the manual, keep the existing buffers tagged **ADwin loopback**. |

The shipped ramp source at `VB6/ADwin/sineout.bas` samples once per timer event and stores both arrays in modes 2 and 3, up to one million samples. Time uses the returned FPar_6 step. The post-ramp history transfer uses the next index minus two, accounting for the initial index of one and the final counter advance for the unsaved zero event. Legacy result counters and dense diagnostic plots retain their existing convention. FPar_4 and FPar_5 are the firmware's running absolute monitor and DAC peaks. Peaks computed from the buffers carry separate provenance. Interrupted ramps retain telemetry available at interruption. The bulk transfer adds wall time between firings after the coil reaches zero. Capture adds no register writes or sleeps.

## Drive cap and plausibility checks

Each coil and frequency selects one of two guard modes. AF Tuner matches board, DAC, ADC and relays against `RAPID_CONFIG` (default `~/.rapid/config.json`) and checks each sweep point before arming. Commissioning requires an enabled ADwin station and a positive configured DAC voltage limit for the coil. Field-based RAPID treatments still use the existing monitor-to-field calibration to plan a requested mT value. AF Tuner and AF Field Calibration support explicit-voltage trials.

| Mode | Drive cap | Readback action |
| --- | --- | --- |
| **Commissioning** | The configured coil DAC limit and native ADwin limits apply. Main retains its existing ramp registers, feedback mode and timing. | Commissioning has no field or plausibility bound. Ratio drift on a completed firing warns and subsequent passes may proceed. |
| **Calibrated** | The drive-to-field curve can lower the configured ceiling. | The host can stop on a high or low monitor mismatch or invalid telemetry at its checks. Disabling plausibility checks with `guard_enabled` retains the calibrated cap. |

Commissioning displays `WARNING  Readback guard in commissioning mode: no accepted drive calibration for <coil>`. Acknowledge at the AF Tuner confirmation dialog or at RAPID treatment admission before the first commissioning firing. Acknowledgement lasts one app session. The warning stays visible after acknowledgement. Missing calibration at one frequency does not remove the calibrated guard from other frequencies. Invalid accepted calibration data blocks before arming.

Commissioning records are tagged `guard_mode="commissioning"` and request both full post-ramp buffers wherever the firmware stores them. The post-ramp drift check compares monitor/DAC peak ratios to the median of up to the first three usable firings for that coil, frequency and wiring in the app session. It warns when the ratio changes by more than 30%. Peaks near the ADC noise floor or at the rails cannot seed the baseline. A stable readback fault can be present from the first firing. The baseline is a relative diagnostic reference with no independent field measurement. No-comm treatments exercise the calibrated comparison with synthetic telemetry when a transfer is available.

Calibrated operation uses at least two increasing `[DAC V, monitor V, 908A mT]` points, plus implicit zero. In station `af_demag` settings, use `axial_drive_calibration` and `transverse_drive_calibration` at their configured frequencies. For other frequencies, use the corresponding coil's `*_drive_calibration_by_hz` mapping with frequency-in-Hz keys. Coil transfer can vary near resonance.

- `guard_enabled` defaults to true. After the later of `guard_settle_s` (default 0.1 s) and three carrier periods, use the existing 0.2 s polls. Two FPar_5 drive reads bracket the FPar_4 monitor read. Compare with the expected monitor peaks at both drive readings. Check the completed ramp's peak registers too, including firings short enough to finish between polls.
- `guard_tolerance` defaults to three times the median fractional monitor residual at the calibration knots, each predicted from its two neighbors, bounded to 15–30%. Add ten ADC counts of absolute allowance. A high or low mismatch stops the process, zeros both DACs and verifies relay clear through the existing recovery path. History records the reason and subsequent passes or sweep points stop.
- Invert the independent DAC-to-field curve at the lower of the station hardware field cap and the highest measured field. Multiply by `guard_drive_margin` (default 1.0, configurable down to a positive fraction). Allow for the firmware's increment-before-limit behavior with two timer increments and two DAC counts. Use the tighter FPar_35 and FPar_36 thresholds in monitored modes. Refuse fixed-drive points above their guarded FPar_35 limit. The cap applies with plausibility checks disabled and with zero monitor signal.

AFMAX selects the configured field maximum for each coil and uses the same mode-2 feedback as other treatments. In `sineout.bas`, modes 1 and 2 slow or end ramp-up using ADC feedback. The firmware can enter `ACPHASE_OVERRAMP`, where FPar_36 bounds further DAC drive. Auto-tune and field calibration use fixed-drive mode 3. Auto-tune ranks frequencies by the returned peak, and calibration checks each point against the independent meter. The older `VB6/ADwin/ad.bas` also contains a monitor-driven phase transition and DC switching. The guarded native route loads process 1 from `sineout.T91`.

ADwin regulates between host polls. Its legacy code increments before testing the configured threshold, and mode 2 can continue above the nominal request during overramp. Preventing DAC overshoot within a ramp requires firmware clamping at each DAC write. A DAC cap also cannot establish the actual field if amplifier gain changes. Verified host recovery stops the process and zeros the DACs. The shipped process has no host command for a synchronized controlled descent during a fault. A bench-qualified firmware change should clamp each DAC write, compare cycle-windowed ADC and DAC amplitudes after settling, latch and report the trip and samples, and enter a qualified controlled ramp-down. Verify the compiled process and timer budget on the board before relying on those changes.

## Build a drive calibration from commissioning records

For each coil and frequency, review the waveforms and pair complete physical firings with independently measured 908A peaks for the same firing. The API uses the saved ADC and commanded DAC sample peaks and the magnitude of the 908A reading. Pass signed 908A values in mT, or use `None` when the history record already contains `gaussmeter_peak_mT`.

```python
from rapidpy_common.af_history import AfHistory
from rapidpy_common.af_readback_guard import commissioning_drive_calibration

history = AfHistory()
points = commissioning_drive_calibration([
    (history.load_waveform(first_firing_id).metadata, first_908a_peak_mT),
    (history.load_waveform(second_firing_id).metadata, second_908a_peak_mT),
])
```

The API returns increasing triples for operator review. Inspect readback clipping, distortion, fit residuals and the usable field range before accepting the points for the corresponding station and frequency. The function only returns candidate data and makes no station settings changes. Existing AF Field Calibration has a separate operator approval step that saves both the monitor-to-field curve and the drive triples. Its evidence records `adwin.ramp_peak_v`, `adwin.monitor_peak_v`, and signed `peak.peak_mT`.

## Storage and query API

- The shared default on Windows is `%LOCALAPPDATA%/RAPID/af_history`. On other systems it is `$XDG_STATE_HOME/rapid/af_history` or `~/.local/state/rapid/af_history`. Set `RAPID_AF_HISTORY_DIR` in each app to use a different local, unsynced folder or locate older history. Move older monthly shards with all writers stopped. `RAPID_AF_HISTORY_DISABLED=1` skips routine collection. Commissioning always attempts to record its firings.
- Monthly SQLite files use WAL and full synchronous transactions. Metadata, waveforms and previews commit together. A separate storage process handles analysis, compression and lock retries. The handoff queue holds compact unsigned 16-bit arrays with an aggregate four-million-count budget and eight pending items. Overflow and persistent I/O errors warn. An interrupted app can lose queued records. Schema v2 adds DAC waveforms, reads v1 files and upgrades a shard on its next write.
- ADC and DAC conversion uses `(count - 32768) * 20 / 65536`. The optional signed monitor-to-field curve uses piecewise-linear interpolation with zero and last-segment extrapolation. Its calibrated peak appears as `estimated_peak_mT`. The independent signed 908A reading appears as `gaussmeter_peak_mT`. Waveforms retain the v1 lossless XZ format storing byte-shuffled, zigzag-encoded 16-bit sine-prediction residuals. The coefficient is `round(131072 * cos(2 pi f dt))`.
- `list_firings` filters by date, source, coil, outcome, specimen and chain. `load_waveform(id)` returns both sample timelines, raw counts, volts, optional estimated mT and the DAC envelope. `load_preview(id)` and `compare(ids)` return min/max previews and the DAC envelope without decompressing waveforms. `peak_series(coil=...)` returns peak metadata. `transfer_series(coil=...)` returns absolute monitor-to-drive peak ratios with their sources. Compare like frequencies and drive levels when plotting trends.
- The AF Tuner backend in `af_tuner.history.FiringHistory` provides paged metadata (`list_page`), previews and full samples (`load_firing`), preview overlays (`compare`), chronological peak and transfer points (`trend`), and lossless CSV export (`export_csv`). Run these disk operations on a worker. The listing and trend filters also support operation, the exact recorded frequency in Hz, and simulated or physical firings. Trend points retain the firing metadata for provenance and waveform lookup. Refresh from the first page when newly recorded firings should appear.
- `readback_diagnostics` contains rail count, clipping, near-peak repeated-code flat tops and a Hann-windowed spectrum through harmonic ten below Nyquist. THD is the root-sum-square harmonic amplitude divided by the fundamental. The spectrum uses the dwell when it spans four periods, or a near-peak window otherwise. Flat tops below the ADC rails can originate upstream. Short or low-level captures can lack a spectrum.
- From the checkout, run `python RapidPy/rapidpy_common/af_history.py list` or `python RapidPy/rapidpy_common/af_history.py export FIRING_ID new-file.csv`. CSV includes metadata, raw ADC and DAC codes, volts and the estimated field when available.

## Localizing a readback fault

1. Compare a coils-off **ADwin loopback** with a healthy baseline at similar DAC amplitude, ADC channel, frequency and sample rate. A gain error, clipping or new harmonics in loopback implicate the ADwin DAC/ADC path, loopback wiring or process/scaling. Check DAC voltage and ADC input against a separate reference to distinguish ADC and DAC faults. If samples are healthy and the firmware peak disagrees, investigate process peak accumulation and register interpretation.
2. Compare the coil firing's DAC envelope and readback against the loopback and prior firings on the same coil. A healthy loopback with a changed coil transfer points to the additional amplifier, coil or coupler path.
3. Compare the independent 908A peak with the DAC-predicted and monitor-estimated fields. A normal or high 908A peak with low monitor points to the coupler/readback chain when loopback is clean. A low 908A peak that tracks the low monitor points to reduced amplifier/coil output. Verify probe placement, range, polarity and units. The 908A peak alone cannot identify waveform distortion.

The new bulk transfer and guard have been exercised with fakes. Bench qualification and an interactive history viewer are pending.
