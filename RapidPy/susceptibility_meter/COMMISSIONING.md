# Commissioning the Bartington MS2 with an MS2B sensor

The RS-232 connection is on the MS2 meter. The MS2B sensor connects to the
meter's front-panel socket with the supplied 50 Ω TNC cable. RAPID's diagnostics
are bench features verified with fake serial and software loopback. Berkeley's
P4 connector was traced to COM6. The station meter's serial response and
calibration still need verification. [OM0408/51 pp. 8, 15–16](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=15)

## Serial interface facts

| Rear selector | Application | App serial settings |
| --- | --- | --- |
| A | Standard MS2, Multisus2 or Bartsoft | `1200,N,7,2` |
| B | X/T or GeoLab, matching the station's VB6 bit framing | `1200,N,8,2` |
| C | 9600 baud option, e.g. Geotek conveyor | `9600,N,8,2` |

Read the physical selector before choosing settings. All three positions use
one start bit, no parity and two stop bits. The station's VB6 profile specifies
1200,N,8,2. [OM0408/51 pp. 18, 22, 58](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=22) · [VB6 form](../../VB6/frmSusceptibilityMeter.frm) · [Station INI](../../VB6/settings/Paleomag_v3.INI)

| MS2 rear 4-pin Fischer | PC-side 9-pin D-sub | Signal path |
| --- | --- | --- |
| 1 | 5 | Signal common |
| 2 | 2 | MS2 TX to PC RX |
| 3 | 3 | PC TX to MS2 RX |
| 4 | No connection in the PC lead | Rear-panel drawing labels this optional Va |

Connect the supplied Bartington lead directly to a standard PC serial port. If
an extension is needed on the 9-pin side, use straight-through wiring on pins
2, 3 and 5. A null-modem adapter swaps the data lines that the Bartington lead
already routes to the proper destinations. Older meters came with a three-piece
cable assembly. Use all three matching pieces if the station has that version.
[OM0408/51 pp. 15, 23, 58](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=23)

The meter uses its internal battery and rear power input. The manual specifies
inactive serial control lines and no hardware handshaking. It lists PC-side
links 4–6 and 7–8 in the supplied cable, with no corresponding Fischer pins.
Live modem indications can therefore reflect the lead or adapter rather than
the meter's readiness. VB6 enables DTR in its port settings and deasserts RTS
before each write. Diagnostics defaults to DTR high and RTS low to match that
station behavior.
[OM0408/51 pp. 17–18, 22–23](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=17) · [VB6 form](../../VB6/frmSusceptibilityMeter.frm)

No separate remote mode is documented. SI and CGS both power the meter on.
Center the front-panel M/Z toggle for individual measurements. Either range can
communicate. Start at ×1 for a quicker test and match the app's units and range
to the meter. [OM0408/51 pp. 14–17](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=14) · [Bartington Multisus manual OM1131 p. 5](https://manualzz.com/doc/35126660/operation-manual-for)

- Send uppercase `M` + CR (`4D 0D`) for one measurement or uppercase `Z` + CR
  (`5A 0D`) for one air zero. The meter returns to idle on other characters.
  CRLF is the VB6 variant. One stop bit and alternate control-line levels are
  bench experiments. The vendor specifies CR and two stop bits. [OM0408/51 pp. 17, 22](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=17) · [VB6 form](../../VB6/frmSusceptibilityMeter.frm)
- One measurement returns an ASCII sign, four digits and CR, for example
  `+0123\r` (`2B 30 31 32 33 0D`). A front-panel **M** press produces the same
  serial output. An idle meter ordinarily stays quiet, and a zero produces
  no reply. It takes one measurement period for either action. At ×1 the
  MS2B takes 1.2 s in CGS or 1.5 s in SI. At ×0.1 it takes 12 s in CGS or 15 s
  in SI. [OM0408/51 pp. 17, 22](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=17) · [DS0020/27 p. 6](https://www.bartingtondownloads.com/wp-content/uploads/DS0020.pdf#page=6)
- Power-on can produce invalid serial characters. The manual gives no fixed
  serial startup delay and advises clearing startup bytes for its software.
  For stable MS2B readings it specifies 10–15 minutes of warm-up. A weak battery
  can eventually stop serial communications. Use the approved mains adapter
  where available and check that the display responds. [OM0408/51 pp. 29, 58](https://www.bartingtondownloads.com/wp-content/uploads/OM0408.pdf#page=58)

## Bench checklist

1. Open **RapidPy Susceptibility Meter** from the RapidPy Start menu, or run
   `python RapidPy/susceptibility_meter/main.py` from the source checkout with
   PySide6 and pyserial installed. Leave **Connect** disconnected during
   diagnostics. Close other software that owns the meter's port.
2. Select **COM6** for Berkeley's **P4** connector. If the station wiring has
   changed, trace the lead and verify the port against Device Manager or the
   card's mapping. Leave other instruments and their ports alone.
3. To recheck the mapping, disconnect the meter lead from P4. Fit a loopback
   plug or a paper clip bridging **only pins 2 and 3** on that octopus connector.
   Select the candidate COM port, click **Loopback test**, and confirm the
   short on the identified port. An exact echo verifies the PC path to the
   short. If it fails, recheck the pin numbers, connection and port mapping
   before another attempt. Use a different COM candidate only after verifying
   it has no other instrument attached. Remove the short before reconnecting
   the meter.
4. Reconnect the Bartington lead and sensor. Set the meter to CGS ×1 with the
   toggle centered, power it on, and allow it to warm up. Set the app serial
   settings to match the rear selector, with **DTR high** checked and **RTS
   high** clear. Match the app's front-panel units and range, too.
5. Click **Passive Listen**, press the meter's physical **M** button once,
   and wait for the display and a signed reading in the console. The console
   records timestamped hex and ASCII representations of the bytes it reads.
   If the display changes but RX stays empty or garbled, recheck the port,
   selector, lead continuity and meter power. Modem input levels alone do not
   establish communication. Click **Stop listening** before running a probe.
6. Select **M (measure)** and **CR**, then click **Send one probe**. Compare
   the logged RX with the meter display. If manual **M** sends data but the
   probe yields silence, check PC TX (D-sub pin 3 to Fischer pin 3). Compare
   CRLF, a different DTR/RTS setting, or one stop bit by changing one setting
   and clicking once per attempt. Keep a record of the successful settings.
   For **Z (zero in air)**, empty the sensor and verify the display after the
   cycle. Silence is expected. Follow with a separate **M** probe if needed.
7. Click **Test MS2** to request one reading with CR per documented serial mode
   until the meter replies. It tries the entered mode first if it is one of
   those modes, then saves the mode that gets a signed reading. Record the P4
   COM number, selector position, front-panel settings and raw traces with the
   station handoff. The standalone app uses CR, DTR high and RTS low for
   normal acquisition after you click **Connect**.
