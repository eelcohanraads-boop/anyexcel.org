# 01 ESG energy request

Retailer Brightwater Stores Group asks supplier Tollens Bakkerijen for monthly energy use per site for January to June 2025. The template has a title block; the header is on row 6.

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
- The month must be a real date, not the text "januari 2025".
- Meternummer is not asked for and must be left out.

Judgement call: the free-text comment is copied in Dutch, not translated.
