# 11 Timesheets into payroll

Groenveld Cleaning sends weekly hours to Lindholm Payroll Services. Each of the three teams keeps its own timesheet in its own layout; they are stacked into one payroll import (60 rows).

Sources:

- A (xlsx, Team Noord): date cell, In and Out as time cells, break in minutes, no hours column.
- B (csv, comma, Team Zuid): ISO dates, times as "7:30 AM" text, break as "0:30", hours as decimal (8.00), type as N or O.
- C (xlsx, Team Oost): year-week plus weekday name in place of a date, times as hh:mm:ss, break in decimal hours, duration as [h]:mm, employee number as a number.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Employee no. | Emp | copy as text |
| Employee name | Name | copy |
| Work date | Date | copy date; target format dd/mm/yyyy |
| ISO week | Date | derive: 2025-03-10 is 2025-W11 |
| Start time, End time | In, Out | copy time |
| Break (min) | Break min | copy |
| Hours worked | In, Out, Break min | calculated: Out - In - break, as a duration (fraction of a day) |
| Hour type | Type | copy |
| Cost centre | CC | copy as text |

Traps:

- Hours worked is a duration: 8:00 is stored as 0.3333, not 8.
- Source B: "4:00 PM" is 16:00; decimal 8.50 hours is 8:30.
- Source C: the date must be built from "2025-W12" plus "Wed"; employee 417 must become 00417.
- Source A has no hours column; source B and C have one that should agree with the calculation.
