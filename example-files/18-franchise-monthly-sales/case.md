# 18 Monthly sales report to a franchisor

Franchisee Copperpot Harrogate reports quarterly to Copperpot Kitchens Franchising. Its till system gives one file per month, each in a different layout; the three months are stacked (18 rows).

Sources:

- A (xlsx, January): title block above the header, period as text "January 2025", amounts in £ cells, discount as plain number 7.5.
- B (csv, comma, February): period as "2025-02", amounts as "£1,234.50" text, discount as "7.5%" text.
- C (xlsx, March): month as a date, lower-case categories, discount as 0.075 in a % cell, no Net column.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Outlet code | Outlet | copy |
| Month | Period | "January 2025" to date 2025-01-01, shown as mmmm yyyy |
| Product category | Category | copy; must match the list |
| Units sold | Qty | copy |
| Net sales, VAT, Gross sales | Net, VAT, Gross | copy numbers |
| Discount rate | Disc % | 7.5 to 0.075 |

Traps:

- Source A has two title rows and an empty row above its header.
- Source B amounts are text with a symbol and a thousands comma.
- Source C lacks Net sales: Net = Gross - VAT. Its categories need the capitalisation of the list.
- Three notations of the same discount: 7.5, "7.5%" and 0.075.
