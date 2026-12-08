# 15 Shipping manifest / packing list

Forwarder Tidewater Freight Forwarding needs a manifest for a chilled and frozen shipment of Brixham Dairy & Deli. The template has a two-row header (merged groups on row 1) and two formula columns.

Sources:

- A (xlsx, packing list): total pieces and pieces per carton, weight in lb, carton size in inches in one text field, temperature in °F, hazmat as Y/N.
- B (csv, semicolon, decimal comma): cartons, kg, three mm columns, °C, dangerous goods as true/false.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| Shipment ref, Pallet no., Item code, Description | Shipment, Pallet, SKU, Product | copy |
| Cartons | Qty (pcs), Pcs/ctn | pieces / pieces per carton |
| Units per carton | Pcs/ctn | copy |
| Total units, Total gross weight (kg) | (formulas in template) | do not write |
| Gross weight per carton (kg) | Ctn weight (lb) | x 0.45359237, 2 decimals |
| Length, Width, Height (cm) | Carton size (in) | split "16 x 12 x 10", x 2.54, 1 decimal |
| Temperature set point (°C) | Temp (°F) | (F - 32) x 5 / 9, 1 decimal |
| Dangerous goods | Hazmat | Y = Yes, N = No |

Traps:

- Qty (pcs) is pieces, the target asks for cartons.
- 0 °F is -17.8 °C; a tool that skips zero values loses the frozen lines.
- Two template columns are formulas and must stay formulas.
- Lot no and Best before are not asked for.
