# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This project automates the conversion of Oracle Cloud pricing estimates into sales-ready Bills of Materials (BOMs). An enterprise cloud architect collects resource consumption data, sizes current-to-future-state migrations, and outputs `Customer-[name].xlsx` files from Oracle's pricing calculator. The automation script populates pre-built `Cloud-BOM-[name].xlsm` templates so sales teams get structured, formula-driven pricing workbooks.

## Essential Commands

```bash
# Run the BOM populator (processes all customers in one pass)
python3 populate_bom.py
```

**Dependency**: `openpyxl` (Python 3). Install if missing: `pip3 install openpyxl`

## Architecture & File Layout

```
Excel/                          # Reference/tool workbooks (not customer-specific)
  Commercial_BOM_Modeling_Tool_*.xlsm
  Commercial_Pricing_Calc_*.xlsm
  Consumption_Modeling_Tool_*.xlsm
  Commercial_Cloud_Modeling_Tool_*.xlsm

Excel/CustomerBOM/              # Per-customer working directory
  Customer-[name].xlsx          # Source: Oracle pricing calculator export
  Cloud-BOM-[name].xlsm         # Target: macro-enabled sales BOM template

populate_bom.py                 # Automation script
```

## Data Flow

1. **Source** (`Customer-[name].xlsx`): Single sheet (e.g. "PAAS") exported from Oracle's pricing calculator. SKUs are in **Column A** (alphanumeric, always start with `B`). Quantities are in **Column C** ("Part Qty").

2. **Target** (`Cloud-BOM-[name].xlsm`): Macro-enabled workbook with 15 sheets. The script writes to the **`OCI_OptA`** sheet only:
   - SKU → **Column B**, rows 17–81
   - Quantity → **Column J**, rows 17–81
   - All other columns (C–I, K–L) contain VLOOKUP/formula logic that auto-populates from a `PriceList_OCI` reference table — do not overwrite them.

3. **Script logic** (`populate_bom.py`): Globs `Customer-*.xlsx`, matches each to its `Cloud-BOM-*.xlsm` by customer name, then for each pair:
   - Unhides all rows 17–81 (so the file opens in Full Price List state)
   - Clears B17:B81, J17:J81, and resets the AB visibility cache
   - Writes scraped SKU/qty pairs sequentially from row 17
   - Stamps column AB with "ROW" (populated rows) or "BLANK" (empty rows)

## Write Strategy — ZIP/XML Surgery

The script does **not** use openpyxl to write the `.xlsm`. Instead it treats the file as a ZIP archive and edits only the target sheet's XML (`xl/worksheets/sheetN.xml`) directly. Every other entry in the ZIP (drawings, shapes, VBA binary, other sheets) is copied byte-for-byte. This avoids the openpyxl limitation that corrupts drawing shapes when saving macro-enabled workbooks.

openpyxl is still used read-only to parse the source `Customer-[name].xlsx` files.

## BOM / Full Price List Button Behavior

The `OCI_OptA` sheet has two view-toggle buttons driven by VBA macros:

- **Full Price List** (`Cloud_OCA_FPL`): Unhides all rows 17–155. Shows every line in the price list.
- **My BOM** (`Cloud_OCA_BOM`): Iterates rows 17–155 and hides any row where **column AB = `"BLANK"`**.

Column AB contains the formula `=IF(AND(ISBLANK(J),ISBLANK(M),ISBLANK(P),ISBLANK(S),ISBLANK(V),ISBLANK(Y)),"BLANK","ROW")`. A row is visible in My BOM view only when at least one of the six quantity columns (J, M, P, S, V, Y) has a value.

The script writes to column J (Option A quantity) and stamps the AB **cached value** directly (`"ROW"` for populated rows, `"BLANK"` for empty rows). This ensures the macro sees the correct visibility state immediately on button click, without waiting for Excel to recalculate the formula. The script also clears the `hidden` row attribute for all rows 17–81 so the file always opens in a fully visible state regardless of which view was active when it was last saved.

## Reusing the Template for a New Customer

1. Rename `Cloud-BOM-Testcustomer.xlsm` → `Cloud-BOM-[NewName].xlsm`
2. Place the matching `Customer-[NewName].xlsx` export in `Excel/CustomerBOM/`
3. Run `python3 populate_bom.py`

The script clears rows 17–81 before writing, so previous customer data is always replaced cleanly.

## Known Constraints

- `Cloud-BOM-[name].xlsm` must already exist before running the script — the script does not create new BOM files from a blank template.
- The script supports up to 65 SKUs per customer (rows 17–81). If a source file contains more, the extras are silently dropped.
- Macros in the `.xlsm` are never executed by the script. The VBA binary is preserved but Python has no ability to run it.
- Always close the `.xlsm` in Excel before running the script. Writing to an open file produces a corrupt ZIP.
