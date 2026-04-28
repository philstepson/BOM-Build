# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This project converts Oracle Cloud pricing calculator exports into styled, formula-driven sales BOMs that salespeople and business development teams can use directly in Excel. An enterprise cloud architect sizes a customer's workload using Oracle's online pricing tool and exports the result as a `.xlsx` file. The automation script reads that export and produces a clean, customer-specific BOM workbook — no manual formatting required.

## Essential Commands

```bash
# Process all calculator exports found in Excel/
python3 generate_bom.py

# Process a specific file
python3 generate_bom.py "Excel/Calculator-SKUs .xlsx"
```

**Dependency**: `openpyxl` (Python 3). Install if missing: `pip3 install openpyxl`

## Architecture & File Layout

```
Excel/                          # Drop calculator exports here
  [CustomerName].xlsx           # Source: Oracle pricing calculator export

Excel/CustomerBOM/              # Script writes output here
  [CustomerName].xlsx           # Output: styled sales BOM workbook

Excel/SAMPLE.xlsx               # Reference: target column/formula layout example

generate_bom.py                 # Main script (replaces populate_bom.py)
populate_bom.py                 # Legacy script — retained for reference only
```

## Data Flow

### 1. Source — Oracle Calculator Export (`[CustomerName].xlsx`)

Single sheet (e.g. `PAAS`) exported from Oracle's online pricing calculator.

| Column | Header | Content |
|--------|--------|---------|
| A | Part | SKU (alphanumeric, always starts with `B`). Blank on category-header rows. |
| B | Description | Product name. On category-header rows this is the group name. |
| C | Part Qty | Quantity of the part |
| D | Instance Qty | Number of instances |
| E | Usage Qty | Hours per month (744) or 1 for storage/flat |
| F | Unit Price | List price per unit |
| G | Monthly Cost | Calculated by Oracle's tool (used for reconciliation only) |

Category-header rows have a blank Part (col A) and a non-blank Description (col B). The script uses these to group SKUs in the output.

### 2. Output — Sales BOM (`Excel/CustomerBOM/[CustomerName].xlsx`)

Named identically to the input file. Produced fresh on every run.

**Sheet: `BOM`**

| Row | Content |
|-----|---------|
| 1 | Discount input: label in G1, yellow input cell in H1 (default `0%`) |
| 2 | Blank spacer |
| 3 | Column headers (frozen — stays visible while scrolling) |
| 4+ | Product category headers, SKU data rows, subtotal rows, grand total |

**Columns:**

| Col | Header | Content |
|-----|--------|---------|
| A | SKU | Part number from source |
| B | Description | Product description (width 80) |
| C | Part Qty | From source |
| D | Instance Qty | From source |
| E | Usage Qty | From source |
| F | Unit Price | From source |
| G | List Cost / Month | Formula `=C*D*E*F` |
| H | %DSC Monthly | Formula `=G*(1-$H$1)` — applies discount from H1 |
| I | List Cost / Year | Formula `=H*12` — based on discounted monthly |

**Grouping rows:**
- **Category header** — spans all 9 columns, light pink fill, dark red text
- **Subtotal** — sums G, H, I for the category group, light grey fill
- **Grand Total** — sums all subtotals, bright red fill, white text

### 3. Script Logic (`generate_bom.py`)

1. **Parse** the source `.xlsx` — iterates rows, identifies category-header rows (blank Part, non-blank Description) and SKU rows (Part starts with `B`)
2. **Build** the output workbook from scratch using openpyxl — applies styles, writes formulas, sets column widths, freezes panes
3. **Save** to `Excel/CustomerBOM/[name].xlsx`

The script does not modify the source file. All cost columns in the output are live Excel formulas — changing the discount cell (H1) instantly recalculates `%DSC Monthly` and `List Cost / Year` for every row, subtotal, and grand total.

## Discount Feature

The yellow cell **H1** is the only input field a salesperson needs to touch. Enter a decimal:
- `0` → no discount (default)
- `0.10` → 10% discount
- `0.25` → 25% discount

All downstream values recalculate automatically.

## Adding a New Customer

1. Export the customer's sizing from Oracle's online pricing calculator as `.xlsx`
2. Place the file in `Excel/` (any name — the output will use the same name)
3. Run `python3 generate_bom.py`
4. Open `Excel/CustomerBOM/[name].xlsx` in Excel

The script overwrites any existing output file with the same name, so re-running after a pricing update is always safe.

## Color Scheme

| Element | Fill | Text |
|---------|------|------|
| Column headers | Bright red `FF0000` | White |
| Category headers | Very light pink `FFE0E0` | Dark red `990000` |
| Data rows (odd) | White `FFFFFF` | Dark |
| Data rows (even) | Near-white `F9F9F9` | Dark |
| Subtotal rows | Very light grey `F2F2F2` | Dark grey `444444` |
| Grand Total | Bright red `FF0000` | White |
| Discount input | Yellow `FFFF99` | Dark |

## Known Constraints

- The source file must follow Oracle's standard calculator export format (Part in col A, Description in col B, quantities in cols C–E, unit price in col F).
- The script supports any number of SKUs and categories — there is no row cap.
- Always close the output `.xlsx` in Excel before re-running. Writing to an open file will fail.
- `SAMPLE.xlsx` in `Excel/` is a reference layout example — it is excluded from auto-glob processing.

## Legacy Notes

`populate_bom.py` was the original automation script. It used ZIP/XML surgery to write SKUs and quantities into pre-built macro-enabled `.xlsm` template files (`Cloud-BOM-[name].xlsm`) that contained VBA row-visibility toggle buttons. That approach is superseded by `generate_bom.py`, which builds the output workbook from scratch and requires no pre-existing template.
