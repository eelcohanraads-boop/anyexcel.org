# 03 Carbon-border style emissions declaration

Importer Vltava Metals Trading needs embedded emissions per product from supplier Demirkaya Fasteners. The template is invented and has a two-row header: merged group names on row 1, column names on row 2.

Sources:

- A (xlsx): kg and kWh, country as English name, period as "Q1 2025".
- B (csv, semicolon, decimal comma): tonnes, electricity in GJ, country as alpha-3, dates as dd.mm.yyyy text.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Commodity code | HS code | copy as text |
| Goods description | Product | copy |
| Country of origin | Origin | country name to alpha-2 (Turkey = TR, India = IN) |
| Installation ID | (not in source) | leave empty |
| Net mass (t) | Shipped (kg) | / 1000 |
| Direct (tCO2e) | Scope 1 (kg CO2e) | / 1000 |
| Indirect (tCO2e) | Scope 2 (kg CO2e) | / 1000 |
| Specific (tCO2e per t) | Scope 1, Scope 2, Shipped | calculated: (direct + indirect) / mass, 3 decimals |
| Electricity used (MWh) | Electricity (kWh) | / 1000 |
| Start date, End date | Quarter | "Q1 2025" to 01/01/2025 and 31/03/2025 |

Traps:

- The real column names are on row 2; row 1 holds merged group labels.
- One source column (Quarter) fills two target columns.
- Source B gives GJ: MWh = GJ / 3.6.

Required column not in any source: Installation ID. The expected file leaves it empty; a tool should flag it.
