# 24 Meter readings

Calder Energy Monitoring collects meter readings of Stadhuys Offices from 15 March to 11 April 2025. The template wants one UTC timestamp per reading. The period includes the switch to summer time on 30 March.

Sources:

- A (xlsx, logger export): date and time in two cells plus a TZ column; two loggers record in UTC, two in local time (CET or CEST). Units per row: kWh, GJ, m3, l.
- B (csv, comma, portal download): ISO 8601 local timestamps with offset (2025-03-15T06:00:00+01:00), values already in target units.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Meter ID | Meter | copy |
| Building | Building | copy |
| Meter type | Type | copy |
| Reading timestamp (UTC) | Date, Time, TZ | combine date and time; UTC as is, CET minus 1 hour, CEST minus 2 hours |
| Reading value | Reading, Unit | kWh / 1000; GJ / 3.6; l / 1000; m3 as is; 3 decimals |
| Unit | Unit | kWh and GJ = MWh; l and m3 = m3 |
| Read type | Quality | A = Actual, E = Estimated |

Traps:

- Rows marked UTC must not be shifted; local rows must be, and the offset changes on 30 March.
- Two source cells (date, time) fill one target cell.
- The unit, and so the conversion factor, differs per row.
- Logger serial is not asked for.
