# 10 Bank transactions into bookkeeping

A company loads its 2025 bank transactions (3,000 rows) into the import template of the invented bookkeeping package Fennick Books. The target wants one signed amount per row.

Sources:

- A (csv, semicolon, Dutch headers, bank download): dates as yyyymmdd text, positive amount with decimal comma plus an Af/Bij column, Dutch transaction types, running balance.
- B (xlsx, statement): real dates, separate Debit and Credit columns, IBANs with spaces, type codes.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Booking date | Boekdatum | text yyyymmdd to date |
| Value date | Valutadatum | text yyyymmdd to date |
| Account IBAN | Rekening | copy |
| Counterparty name | Naam tegenpartij | copy |
| Counterparty IBAN | Tegenrekening | copy (empty for card, interest, fee) |
| Description | Omschrijving | copy |
| Amount | Bedrag, Af Bij | decimal comma to number; Af = negative, Bij = positive |
| Currency | Munt | copy |
| Transaction type | Mutatiesoort | Overschrijving = Transfer, Incasso = Direct debit, Betaalautomaat = Card payment, Rente = Interest, Kosten = Fee |
| Reference | Kenmerk | copy |

Traps:

- 20250307 is a date, not the number twenty million.
- The sign is in a separate column; ignoring it makes every payment a receipt.
- Saldo na mutatie is not asked for.
- Volume: 3,000 rows; the template only has 100 pre-formatted rows.

All IBANs are fake on purpose (check digits 00, bank code FAKE).
