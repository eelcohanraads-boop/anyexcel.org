# 05 Retailer product data sheet

Hollin & Marsh Department Stores requires new products in its product data sheet. Title block on rows 1 to 3, header on row 5, a Category dropdown and a hidden sheet with group codes.

Sources:

- A (xlsx, item master): EAN stored as a number, weight in kg, dimensions in one text field in mm, country as name.
- B (csv, semicolon, decimal comma): pounds and inches, price as "€ 24,95" text, brand merged into the title.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| GTIN | EAN | number to 13-digit text |
| Supplier article no. | Item | copy as text (leading zeros) |
| Product name, Brand, Units per case | Description, Brand, Case qty | copy |
| Category | Product group | Cookware = Cookware, Knives = Knives and cutlery, Utensils = Kitchen utensils, Bakeware = Bakeware, Textiles = Kitchen textiles, Storage = Food storage |
| Net weight (g) | Weight (kg) | x 1000 |
| Length, Width, Height (cm) | Dimensions LxWxH (mm) | split on "x", / 10 |
| Country of origin | Made in | country name to alpha-2 |
| Launch date | Launch | copy date; target format dd/mm/yyyy |
| RRP (EUR) | RRP | copy |

Traps:

- A 13-digit EAN stored as a number shows as 2.00004E+12; it must be written as text with all digits.
- Article numbers such as 004500 must keep their leading zeros.
- Category values must be exactly those of the dropdown list.
- The hidden sheet _validation must stay hidden; Purchase price and Buyer must not be copied.
