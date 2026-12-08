# 16 Customs declaration lines

Importer Aldermoor Fine Foods gives its broker Portside Customs Brokers the lines for an import declaration. Invoices are in USD; the template also wants a statistical value in EUR.

Sources:

- A (xlsx, invoice lines): HS code stored as a number (leading zero lost), origin as country name, amount in a $ formatted cell, delivery terms as "FOB Santos".
- B (csv, comma): HS code with dots (0901.21.00), alpha-2 origin, weight in lb, amount as "USD 1,234.50" text.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Line no. | (row order) | number the lines 1 to 12 in file order; Pos restarts per invoice |
| Invoice number | Invoice | copy |
| Commodity code | HS code | pad to 8 digits, text (9012100 to 09012100) |
| Goods description | Description | copy |
| Country of origin (ISO 3-letter) | Origin | country name to alpha-3 (Brazil = BRA) |
| Net mass (kg), Number of packages | Net weight (kg), Pkgs | copy |
| Invoice value | Amount (USD) | copy |
| Invoice currency | Amount (USD) header | USD |
| Statistical value (EUR) | Amount (USD) | x 0.92, 2 decimals |
| Incoterm | Terms | first three letters ("FOB Santos" to FOB) |
| Preference code | (not in source) | leave empty |

Traps:

- Commodity codes for food start with 0; as numbers they have 7 digits.
- The currency is only in the column header of source A.
- Statistical value needs a conversion; Invoice value stays in USD.

Example rate, not a real one: 1 USD = 0.92 EUR, dated 2 June 2025. Required column not in any source: Preference code (left empty).
