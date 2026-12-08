# 23 Grant budget report

Funder Meridian Arts Foundation wants the financial report of a 2025 project grant in its template. Title block on rows 1 to 5, header on row 7, two formula columns.

Sources:

- A (csv, semicolon, ledger export): European text numbers ("12.500,00"), category codes, own share as a plain number, dates as dd-mm-yyyy, its own Remaining column.
- B (xlsx): title block, period as "FY2025", category names, share as "25%" text, and a Total row below the data.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Budget year | Year | copy (a year, not a date) |
| Cost category | Cat | PERS = Personnel, TRAV = Travel, EQUI = Equipment, MATE = Materials, SUBC = Subcontracting, OVER = Overheads |
| Budget line | Line | copy |
| Approved budget | Budget | "12.500,00" to 12500.00 |
| Actual spend | Actual | "11.234,56" to 11234.56 |
| Variance, Spent % | (formulas in template) | do not write; Remaining is not copied |
| Co-funding share | Own share % | 25 to 0.25 |
| Last invoice date | Last booking | text dd-mm-yyyy to date, shown as d mmm yyyy |
| Notes | Remark | copy |

Traps:

- The source has its own Remaining column; the template calculates Variance itself.
- Source B ends with a Total row that is not a budget line.
- "FY2025" must become the number 2025.
- Rows with a 0% share must show 0%, not stay empty.
