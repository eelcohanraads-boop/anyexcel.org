# 06 Marketplace bulk product upload

Bike shop Fietshoek Outdoor wants to list 30 products on the invented Kopla Marketplace. The target is a comma-separated CSV with a fixed header row; all values are plain text.

Sources:

- A (xlsx, webshop export): lower-case product codes, barcode as a number, price with a € cell format, VAT as 0.21 shown as 21%, weight in kg, Yes/No.
- B (csv, semicolon, decimal comma): price as "€ 24,95" text, VAT as "21%" text, J/N, upper-case descriptions.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| sku | Product code | upper case (fh-1001 to FH-1001) |
| ean | Barcode | 13 digits as text |
| title, brand, category, image_url | Name, Brand, Category, Image | copy |
| price_eur | Price incl. VAT | decimal point, 2 decimals, no symbol (24.95) |
| vat_rate | VAT | 0.21 to 21 (whole number) |
| stock_qty | In stock | copy |
| active | Published | Yes = TRUE, No = FALSE |
| weight_g | Weight (kg) | x 1000, whole number |

Traps:

- The cell shows "€ 24,95" or "21%" but the stored values are 24.95 and 0.21.
- The barcode must not become 2.00009E+12 in the CSV.
- Cost price and Supplier are confidential and must not end up in the upload.
- CSV has no cell formats: every format rule has to be applied in the text itself.
