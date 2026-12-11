# Bartington Susceptibility Meter

Standalone Windows bench app for a powered Bartington MS2 meter with an MS2B
sensor and an RS-232 connection. Hardware commissioning is pending.

## Launch

Open **RapidPy Susceptibility Meter** from the RapidPy Start menu folder after
installation. To build and install from a checkout with PySide6, pyserial,
and PyInstaller in the build environment, run
`RapidPy\susceptibility_meter\build_windows.bat`. For a source checkout, run
`python RapidPy/susceptibility_meter/main.py`.

## Commission the serial link

With the measurement connection closed, use **Diagnostics** to listen for a
front-panel reading, check live modem inputs, verify the selected port with a
pins 2–3 loopback, or send one M/Z probe. Use **Serial settings** for the meter's
rear-selector framing. Follow the [commissioning checklist](COMMISSIONING.md)
for the P4 mapping, cable pinout and probe settings.

## Connect and measure

1. Select the cable's COM port. On the Berkeley station, the P4 breakout lead
   maps to COM6. The bench app defaults to COM6 at `1200,N,8,2` (rear selector
   B). **Import VB6 INI** reads the stored port, framing, and calibration
   factors from the chosen profile. Verify an imported port against the
   current wiring.
2. Match the app's **Meter front-panel units** and **Range** to the physical
   switches. The legacy moment calibration uses **CGS ×1.0**. Use the meter's
   centered Measure/Zero toggle for serial control.
3. Click **Test MS2** to request a reading on the selected port. The test
   tries the three documented serial modes, takes up to about 51 seconds, and
   saves the framing if the meter replies. Then click **Connect** and
   **Zero / air** with the sensor empty. The meter
   normally stays silent on the serial line. Confirm that its display reaches
   zero before inserting the sample. Click **Measure**. The first measurement
   includes a separate lag-calibration reading.
4. For drift correction, follow **Drift correction…** through zero in air,
   measure sample, and measure final air. Keep the intervals between those
   steps similar. The app subtracts half the final air reading before converting
   to moment susceptibility.
5. **Choose CSV…** records completed manual readings. **Start logging** also
   repeats Measure. Use **Continuous** for an open-ended run or **Timed** with a
   duration. **Stop logging** lets an in-progress reading finish. The CSV
   stores the exact CR-terminated reply, values in CGS and SI, the meter range,
   and any drift correction in CGS. A serial error stops acquisition.

[VB6 meter form](../../VB6/frmSusceptibilityMeter.frm) ·
[VB6 standardization](../../VB6/modSusceptibility.bas) ·
[Bartington MS2 manual, sections 4.6 and 5.4–5.6](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=16) ·
[Bartington MS2B cycle times](https://www.bartingtondownloads.com/wp-content/uploads/DS0020.pdf#page=6)
