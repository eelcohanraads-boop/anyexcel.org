# anyexcel.org

Translate any Excel format into any other Excel format.

Upload the template a receiver requires and a file holding your own data in a different layout. The tool maps source columns to target columns, converts formats and units, and returns a file that fits the target template exactly. No user data is stored; only translation templates are saved.

## Status

Design phase. No application code yet: the workflow is designed first, then built.

## Documents

- [Design document](https://claude.ai/artifact/7hSRuaaE1CpAGNqSL8DB9C): concept, principles, workflow, tiers and open questions.
- [Workflow design](https://claude.ai/artifact/VRG2Y2rTm5iyBsf7QsSLQA): five linked screens using an ESG data request as the mock scenario.

Both links are private to the project owner.

## Mock files

`mock-files/` holds the Excel files the workflow design is based on. All companies and figures are fictional.

| File | What it is |
| --- | --- |
| `veldkamp_sustainability_export_2025.xlsx` | Source: a supplier's own export, 12 columns, 4 sites |
| `Norda_Supplier_ESG_Request_2026.xlsx` | Target: the customer's empty template, with format rules, a country dropdown and an instructions sheet |
| `Norda_Supplier_ESG_Request_2026_Veldkamp_EXPECTED.xlsx` | The correct translated result, usable as a test case |
