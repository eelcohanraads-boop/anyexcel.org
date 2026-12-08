# 17 Stock count

Head office of Tamsin Garden Centres collects the half-year stock count of each store in one template. Store 0042 counted in boxes and loose pieces on its own sheet.

Sources:

- A (xlsx, three sheets: Info, Count, Count 2024): only "Count" is relevant. Boxes, loose pieces and pack size; EAN and store code as numbers; date as an Excel serial number in a General cell.
- B (csv, semicolon, scanner): pieces already totalled, week as "26/2025", date as dd.mm.yyyy.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Store code | Store | pad to 4 digits, text (42 to 0042) |
| Count week | Date | derive ISO week: 2025-W26 |
| Count date | Date | serial number 45834 to date 26/06/2025 |
| EAN | EAN | number to 13-digit text |
| Item description | Article | copy |
| Location | Loc | SF = Shop floor, SR = Stockroom, OUT = Outdoor |
| Counted quantity (pieces) | Boxes, Pack size, Loose pcs | boxes x pack size + loose pieces |
| Counted by | Counter | copy |
| Remarks | Note | copy |

Traps:

- The sheet "Count 2024" has the same layout but is last year; it must not be used or stacked.
- Boxes are not pieces; a row with 3 boxes of 12 and 5 loose is 41 pieces.
- The location codes are explained only on the Info sheet.
- A count of 0 is a valid value and must not be left empty.
