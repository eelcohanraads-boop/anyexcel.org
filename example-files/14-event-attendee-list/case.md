# 14 Event attendee list

Harbourline Conference Centre wants the attendee list of a two-day event (18 and 19 September 2025) in its own template, with US-style dates and AM/PM times.

Sources:

- A (xlsx, registration tool): full name in one cell, arrival as date and time in one cell (dd/mm/yyyy hh:mm), national phone numbers, parking as TRUE/FALSE, diet in lower case with "-" for none.
- B (csv, comma): split names, ISO date and "2:30 PM" text time in two columns, ticket codes, parking as Y/N.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| First name, Last name | Name | split: first word is the first name, the rest is the last name |
| Company | Organisation | copy |
| Email | E-mail | copy |
| Phone | Phone, Country | national to international without spaces |
| Ticket type | Ticket | copy; must match the list |
| Arrival date | Arrival | date part; target format mm/dd/yyyy |
| Arrival time | Arrival | time part; target format h:mm AM/PM |
| Dietary requirement | Diet | "-" = None; otherwise capitalise (vegan to Vegan) |
| Needs parking | Parking | TRUE = Yes, FALSE = No |
| Badge name | Name | upper case |

Traps:

- One source cell (date and time) fills two target cells.
- The target shows mm/dd/yyyy; the stored value must be a real date (17 September 2025), not text.
- "-" means no dietary requirement and must become the list value None.
- Registered on and Invoice no are not asked for.
