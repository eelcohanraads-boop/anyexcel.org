# 25 Template with a logo and a text box

The same energy data request as case 01, but Brightwater's template carries the company logo at the top right and a yellow text box with the return deadline. The data, sources and mapping are those of case 01; this case tests what happens to pictures and drawings in the template.

Sources:

- A (xlsx, Dutch headers): one row per site, month and carrier; value with a unit column (kWh for electricity, GJ for gas); month as Dutch text.
- B (csv, comma): year and month in two columns, everything in kWh, share as "85%" text, floor area in square feet, country as 3-letter code.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Site name | Vestiging | copy |
| Country (ISO 2-letter) | Land | Dutch country name to alpha-2 (Nederland = NL, België = BE) |
| Reporting month | Maand | "januari 2025" to date 2025-01-01, shown as mmm yyyy |
| Energy carrier | Energiedrager | Elektriciteit = Electricity, Aardgas = Natural gas |
| Consumption (MWh) | Verbruik + Eenheid | kWh / 1000; GJ / 3.6; round to 3 decimals |
| Renewable share | Aandeel hernieuwbaar | 85 to 0.85 (cell is formatted as %) |
| Floor area (m2) | Vloeroppervlak (m2) | copy |
| Data quality | Gemeten/geschat | Gemeten = Measured, Geschat = Estimated |
| Comment | Opmerking | copy (text stays Dutch) |

Traps:

- The unit differs per row in source A; converting every row as kWh gives wrong gas values.
- Writing 85 into a % cell shows 8500%.
- The filled file must still show the logo. openpyxl keeps pictures only when Pillow is installed.
- openpyxl always drops text boxes and shapes. anyexcel keeps the logo, loses the text box, and warns about that as soon as the template is added.

The expected file keeps both the logo and the text box, as a filled template ideally would. Scoring compares cell values only, so a result without the text box still scores as correct.
