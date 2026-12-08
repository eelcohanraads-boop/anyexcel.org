# 20 Fleet fuel and mileage

Leasing company Ravenmoor Fleet Leasing asks customer Hadley Plumbing & Heating for its fuel log in metric units, with US-style dates and USD amounts. Hadley keeps a workbook in miles and gallons.

Sources:

- A (xlsx, three sheets: Vehicles, Fuel log, Service): only "Fuel log" is relevant. Miles, US gallons, fuel codes DSL/UNL, card number as a number, time as "7:45 AM" text.
- B (csv, comma, fuel card statement): already km and litres, ISO dates, upper-case product names.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Vehicle registration | Plate | copy |
| Fill date | Date | copy date; target format mm/dd/yyyy |
| Odometer (km) | Odometer (mi) | x 1.609344, whole number |
| Fuel volume (l) | Gallons | x 3.785411784 (US gallon), 2 decimals |
| Fuel type | Fuel | DSL = Diesel, UNL = Petrol |
| Fuel cost | Total $ | copy |
| Driver | Driver | copy |
| Fuel card number | Card # | pad to 7 digits, text (47712 to 0047712) |

Traps:

- The workbook has three sheets with overlapping column names (Unit #, Date, Driver, Cost).
- US gallons, not imperial gallons (4.54609 l).
- Time, Unit # and Station are not asked for.
- Fuel type values must match the dropdown; UNL has no literal match.
