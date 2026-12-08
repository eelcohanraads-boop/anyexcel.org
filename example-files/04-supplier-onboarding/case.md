# 04 Supplier onboarding form

Corvane Buying Group wants the supplier master data of a new member in its onboarding form. The form has an Instructions sheet in front and dropdowns fed from a Lists sheet.

Sources:

- A (xlsx, German headers): address in one field, contact as "Last, First", national phone numbers, IBAN with spaces, dates as dd.mm.yyyy text.
- B (csv, comma): split fields, alpha-3 country, lower-case IBAN, TRUE/FALSE, dates as mm/dd/yyyy text.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Supplier name, Legal form, VAT number | Lieferant, Rechtsform, USt-IdNr | copy |
| Street, House number, Postcode, City | Anschrift | split "Street No, Postcode City" |
| Country | Land | German name to alpha-2 (Deutschland = DE, Niederlande = NL, Belgien = BE) |
| IBAN | IBAN | remove spaces |
| Contact first name, Contact last name | Ansprechpartner | split "Last, First" |
| Email | E-Mail | lower case |
| Phone | Telefon | national to international using the country: "0351 555 0142" to +493515550142 |
| Payment terms (days) | Zahlungsziel | number from "30 Tage netto" |
| ISO 9001 certified | ISO 9001 | Ja = Yes, Nein = No |
| Onboarding date | Angelegt am | text dd.mm.yyyy to date |

Traps:

- German postcodes such as 01067 lose the leading zero if treated as numbers.
- House numbers can have a letter (12a); last names can have several words (van der Linden).
- The phone conversion needs the country of the row; the leading 0 is dropped.
- Kreditorennr and Sachbearbeiter are not asked for.

IBANs and VAT numbers are fake on purpose (check digits 00, bank code FAKE, VAT numbers starting with 999).
