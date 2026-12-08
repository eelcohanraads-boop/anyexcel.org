# 12 Employee roster into an HR system

Construction firm Bouwbedrijf Ter Horst moves its 25 employees into the invented HR system Staffora, which supplies an import template with dropdowns.

Sources:

- A (xlsx, Dutch headers): staff number as a number, full name in one cell, dates as dd-mm-yyyy text, part-time percentage as a plain number, J/N, Dutch department names.
- B (csv, comma): split names, ISO dates, FTE as "80%" text, TRUE/FALSE, upper-case departments, contract as P or F.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Employee ID | Personeelsnr | pad to 6 digits, text (412 to 000412) |
| First name, Last name | Naam | split: first word is the first name, the rest is the last name |
| Date of birth | Geboortedatum | text dd-mm-yyyy to date |
| Start date | In dienst | text dd-mm-yyyy to date |
| Department | Afdeling | Uitvoering = Site operations, Kantoor = Office, Werkvoorbereiding = Planning, Magazijn = Warehouse |
| Job title | Functie | copy (stays Dutch) |
| FTE | Deeltijd % | 80 to 0.8 |
| Contract type | Contract | Vast = Permanent, Tijdelijk = Fixed-term |
| Gross monthly salary | Bruto maandloon | copy |
| Company car | Auto v/d zaak | J = Yes, N = No |
| Work email | E-mail | copy |

Traps:

- "Anna van der Linden": last name is "van der Linden", not "Linden".
- FTE 80 written into a % cell shows 8000%.
- 05-03-1988 is 5 March 1988.
- Toestel (phone extension) is not asked for.

Judgement call: job titles are free text and are copied in Dutch, not translated.
