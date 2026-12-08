# 21 Property listings

Estate agent Makelaardij Roosenboom uploads 15 listings to the invented Havenstad Property Portal, which has a template with five dropdown columns.

Sources:

- A (xlsx): address in one field, areas as text with unit ("85 m²"), price as text ("€ 349.000 k.k."), build year as a date (01-01-1987), garden as ja/nee, lower-case list values.
- B (csv, comma): split address, areas in square feet, price as "EUR 349,000" text, year as a number, TRUE/FALSE.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Listing ref, Bedrooms, Energy label | Ref, Beds, Label | copy |
| Street, House number, Postcode, City | Address | split "Street No, 1234 AB City" |
| Property type | Type | apartment = Apartment, terraced = Terraced house, semi-detached = Semi-detached house, detached = Detached house |
| Living area (m2) | Living area | number from "85 m²" |
| Plot area (m2) | Plot | number from text; "-" stays empty |
| Year built | Built | year of the date (01-01-1987 to 1987) |
| Asking price | Price | "€ 349.000 k.k." to 349000 (the dot is a thousands separator) |
| Available from | Available | text dd-mm-yyyy to date |
| Garden | Garden | ja = Yes, nee = No |
| Status | Status | capitalise to match the list |

Traps:

- "€ 349.000" read with a decimal point becomes 349.
- Year built must be the number 1987, not a date and not a serial number.
- A Dutch postcode has a space inside ("3811 CV"); the city follows it.
- Agent and Viewings are not asked for.
