# 13 Customer list into a CRM import

A company imports 500 customers into the invented Relato CRM. The import is a comma-separated CSV with fixed lower-case column names and strict text rules.

Sources:

- A (xlsx): contact as full name, national phone numbers, street and number in one field, country as English name, Yes/No, date cells, some emails in mixed case.
- B (csv, semicolon): whole address in one field, international phone with spaces, opt-in as 1/0, dates as dd.mm.yyyy, upper-case segment.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| external_id, company, postcode, city, segment | Customer no, Company, Postcode, City, Segment | copy |
| first_name, last_name | Contact | split: first word is the first name, the rest is the last name |
| email | Email | lower case |
| phone | Phone, Country | national to international without spaces: "020 555 0123" in NL to +31205550123 |
| street, house_number | Address | split: last token is the house number (may end in a letter) |
| country_code | Country | Netherlands = NL, Germany = DE, Belgium = BE |
| newsletter | Newsletter | Yes = true, No = false (lower case) |
| customer_since | Customer since | date to yyyy-mm-dd text |

Traps:

- German postcodes with a leading zero (01067) and Dutch postcodes with a space (3511 AB) must survive as text.
- The dialling code depends on the country of the row (+31, +49, +32).
- Revenue 2024 and Account manager must not be imported.
- Volume: 500 rows.
