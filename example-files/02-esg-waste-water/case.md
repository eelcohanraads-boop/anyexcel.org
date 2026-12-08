# 02 ESG waste and water

Kestrel Outdoor Brands asks supplier Marwick Textiles for monthly waste and water data for 2025. Each of the three sites keeps its own file; the files must be stacked into one target (36 rows).

Sources:

- A (xlsx, Tilburg): kg and litres, period as text "2025-01".
- B (csv, comma, Greenville): pounds and US gallons, period as "Jan-25", lower-case list values.
- C (xlsx, Chemnitz): already in t and m3, month as a date; the site name is only in the title block above the header, there is no site column.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Site | Site | copy |
| Month | Period | text "2025-01" to date 2025-01-01 |
| Total waste (t) | Waste total (kg) | / 1000 |
| Waste recycled (t) | Recycled (kg) | / 1000 |
| Recycling rate | Recycled (kg), Waste total (kg) | calculated: recycled / total, 4 decimals |
| Hazardous waste (kg) | Hazardous (kg) | copy |
| Water withdrawn (m3) | Water intake (litres) | / 1000, 1 decimal |
| Water discharged (m3) | Effluent (litres) | / 1000, 1 decimal |
| Main treatment route, Data source | Treatment, Basis | copy; must match the dropdown lists |

Traps:

- Source B: 1 lb = 0.45359237 kg and 1 US gallon = 3.785411784 litres; values rounded to the target decimals.
- Source C has no site column; the site must be taken from the title block or file name.
- The recycling rate is a fraction in a % cell (0.6512, not 65.12).
- The hidden sheet _codes must stay in the output, still hidden.

Judgement call: for source C the rate is recalculated from the two tonnages, the "62.5%" text is not copied.
