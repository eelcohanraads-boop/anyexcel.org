# 19 Lab test results

Aquila Beverages wants water test results from its contract lab Labor Steinbach in a fixed upload template with dropdowns for parameter, unit and assessment.

Sources:

- A (xlsx, German headers): date and time in one cell, German parameter names, unit per row, assessment as i.O. / n.i.O., incubation in whole minutes.
- B (csv, comma, US format): mm/dd/yyyy and "02:15:30 PM" in two columns, temperature in °F, incubation in decimal hours, PASS/FAIL.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Sample ID | Probennr | copy |
| Sampling date | Probenahme | date part; target format d mmm yyyy |
| Sampling time | Probenahme | time part; target format hh:mm:ss |
| Parameter | Parameter | pH-Wert = pH, Leitfähigkeit = Conductivity, Nitrat = Nitrate, Temperatur = Temperature, Gesamtkeimzahl = Total plate count |
| Result, Limit | Messwert, Grenzwert | copy |
| Unit | Einheit | "-" = pH units, KBE/ml = CFU/ml, others copy |
| Assessment | Bewertung | i.O. = Pass, n.i.O. = Fail |
| Incubation time | Inkubationszeit (min) | minutes / 1440 as a duration (2880 min shows as 48:00) |
| Analyst, Method | Prüfer, Verfahren | copy |

Traps:

- The unit differs per row; only temperature rows need a conversion in source B ((F - 32) x 5 / 9), value and limit both.
- 48 hours must be the duration 48:00 (stored as 2.0), not the time 00:00.
- Incubation is empty for most parameters and must stay empty.
- Gerät (instrument) is not asked for.
