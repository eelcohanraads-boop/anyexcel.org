# 07 Price list for a wholesaler

Wholesaler Dunmore Wholesale Ltd wants the 2025 price list of Castellane Fine Foods per case, with a separate currency column. The supplier keeps prices per piece.

Sources:

- A (xlsx): price per piece as text with a symbol ("£2.45"), pieces per box, VAT as a plain number (20), dates as dd-mm-yyyy text, minimum order in pieces.
- B (csv, comma): price per case as a plain number, currency column, VAT as "20%" text, ISO dates.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Supplier item code | Art. no. | copy |
| Description | Product | copy |
| Pack size (units per case) | Pcs per box | copy |
| Price per case | Unit price, Pcs per box | strip "£", unit price x pieces per box, 2 decimals |
| Currency | Unit price | symbol £ means GBP |
| VAT rate | VAT % | 20 to 0.20 (cell is a %) |
| Valid from | Valid from | text dd-mm-yyyy to date |
| Valid to | Valid until | text dd-mm-yyyy to date |
| Minimum order (cases) | MOQ (pcs), Pcs per box | pieces / pieces per box |

Traps:

- The target price is per case; copying the unit price gives prices that are too low.
- The currency is only visible as a symbol inside a text value in source A.
- VAT 0 must become 0%, not an empty cell.
- Shelf life and Origin are not asked for.
