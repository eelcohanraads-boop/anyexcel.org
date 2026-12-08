# 09 Invoice lines into an accounting import

Printing company Drukkerij Van Essen moves 500 invoice lines of 2025 into the invented Numera accounting package, which imports a comma-separated CSV with fixed column names.

Sources:

- A (csv, semicolon, BOM): European text numbers ("1.234,56"), dates as dd-mm-yyyy, VAT as a percentage number, extra columns Sales rep and Paid.
- B (xlsx): real dates and numbers, customer code stored as a number (leading zeros lost), VAT rate as 0.21.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| invoice_no | Invoice | copy |
| invoice_date | Date | dd-mm-yyyy to yyyy-mm-dd |
| due_date | Due date | dd-mm-yyyy to yyyy-mm-dd |
| customer_code | Debtor | copy, keep 6 digits |
| description | Text | copy (may contain commas, so the CSV field is quoted) |
| net_amount, vat_amount, gross_amount | Net, VAT, Gross | "1.234,56" to 1234.56 |
| vat_code | VAT % | 21 = H21, 9 = L9, 0 = Z0 |
| currency | Cur | copy |
| gl_account | Ledger | copy |

Traps:

- "1.234,56" read with a decimal point becomes 1.234; "2.500,00" becomes 2.5.
- 03-04-2025 is 3 April, not 4 March.
- Descriptions contain commas ("Flyers A5, 2,500 pcs"); the output must quote them.
- Customer code 000101 must keep its zeros (source B has 101).
