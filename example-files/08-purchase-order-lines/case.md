# 08 Purchase order lines

Supplier Sandwell Linen Supply accepts orders only in its order line template. Altamira Hotels exports purchase order lines from its own system. The Line total column of the template is a formula.

Sources:

- A (xlsx, ERP export): dates as Excel serial numbers in General cells (45730), units as PC/BX/SET, its own Net value column.
- B (csv, comma): dates as mm/dd/yyyy text, price as "$6.80" text, lower-case units.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| PO number | PO | copy as text |
| Line | Pos | copy |
| Order date | Created | serial number (days since 1899-12-30) to date |
| Requested delivery date | Need by | serial number to date |
| Item code, Description, Quantity | Material, Short text, Qty | copy |
| Unit | UoM | PC = EA, BX = BOX, SET = SET |
| Unit price | Net price | copy |
| Line total | (formula in template) | do not write; the formula Quantity x Unit price stays |
| Ship-to site | Deliver to | copy |
| Notes | Item text | copy |

Traps:

- Net value from the source must not overwrite the Line total formula.
- A serial number such as 45730 is a date, not a quantity.
- Unit codes must match the dropdown (EA, BOX, SET).
- The xlsx files are written without cached formula results; open in Excel to see the totals.
