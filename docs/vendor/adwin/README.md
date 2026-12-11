# ADwin vendor documentation

Reference copies of Jäger Computergesteuerte Messtechnik (ADwin) documentation for the station's
ADwin-light-16, downloaded 2026-12-11 from adwin.de. The vendor holds the copyright; the current
versions are always at the source links below.

| File | Source | Notes |
|---|---|---|
| `ADwin-light-16_manual_v3.5_2013-11.pdf` | <https://adwin.de/fr2/downloads/Light-16_eng.PDF> | Hardware manual, version 3.5 (November 2013). §5.1.1 analog inputs; Calibration chapter. |
| `ADwin_Pin-Assignments_eng_2026-10-28.pdf` | <https://www.adwin.de/pub/cd/Pin-Assignments_eng.pdf> | Pin assignments for all current ADwin systems; light-16 Rev. A on pages 3–4, Rev. B from page 6. |
| `ADwin-Pinouts-E_1999-12-01.pdf` | <https://www.adwin.de/pub/cd/ADwin-Pinouts-E.pdf> | Older connector pinouts (ADwin cards, Gold, Pro). Not specific to the light-16. |

## DAC-to-ADC loopback on the light-16 (37-pin D-sub)

The same on every light-16 variant in the 2026 pin-assignment document (PCI, EURO/EXT, with or
without DIO/CO, Rev. A):

| Signal | Pin |
|---|---|
| DAC1 | 1 |
| DAC2 | 2 |
| AGND DAC | 20 |
| ADC01 (+) | 5 |
| ADC01 (−) | 23 |
| ADC03 (+) | 6 |
| ADC03 (−) | 24 |
| +5 V out / +12 V out / −12 V out (supply, never jumper) | 19 / 18 / 36 |

Loopback test connector (manual, Calibration chapter): DAC1 → ADC01(+) and AGND DAC → ADC01(−);
optionally DAC2 → ADC03(+) and AGND DAC → ADC03(−).

- The analog inputs are differential and need a ground connection to the signal source in addition
  to the + and − inputs (§5.1.1). Leave no input floating; tie unused inputs to a defined level.
- Inputs are odd-numbered (ADC01, ADC03 … ADC15). RapidPy's ADC channel 1 is ADC01, the AF
  monitor input VB6 used (`PORT_ACCUR=1`).
