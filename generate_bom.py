"""
generate_bom.py

Reads an Oracle pricing calculator export ([Name].xlsx) and produces a
styled, formula-driven sales BOM ([Name].xlsx) in Excel/CustomerBOM/.

Input format (Oracle calculator export):
  - Single sheet (e.g. "PAAS")
  - Row 6: column headers — Part, Description, Part Qty, Instance Qty,
            Usage Qty, Unit Price, Monthly Cost, ...
  - Data rows: SKUs start with 'B'; blank Part cells are category headers
  - Category header rows have a non-blank Description and a blank Part cell

Output format (CustomerBOM):
  - Row 1:  Discount (%) label in G1, input cell in H1 (yellow, default 0%)
  - Row 2:  Blank spacer
  - Row 3:  Column headers
  - Rows 4+: Product category headers, SKU data rows, subtotal rows
  - Final:   Grand total row

Columns:
  A  SKU
  B  Description          (width 80)
  C  Part Qty
  D  Instance Qty
  E  Usage Qty
  F  Unit Price
  G  List Cost / Month    formula =C*D*E*F
  H  %DSC Monthly         formula =G*(1-$H$1)
  I  List Cost / Year     formula =H*12

Usage:
  python3 generate_bom.py <input_xlsx>

  If no argument is given the script globs Excel/ for any *.xlsx that is
  not already in CustomerBOM/ and processes each one found.
"""

import glob
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ── Constants ────────────────────────────────────────────────────────────────
INPUT_DIR  = os.path.join(os.path.dirname(__file__), "Excel")
OUTPUT_DIR = os.path.join(INPUT_DIR, "CustomerBOM")
DISCOUNT_CELL = "$H$1"

# ── Styles ───────────────────────────────────────────────────────────────────
HEADER_FILL   = PatternFill("solid", fgColor="FF0000")   # bright red
CAT_FILL      = PatternFill("solid", fgColor="FFE0E0")   # very light pink
SUB_FILL      = PatternFill("solid", fgColor="F2F2F2")   # very light grey
TOTAL_FILL    = PatternFill("solid", fgColor="FF0000")   # bright red
DATA_FILL_ODD = PatternFill("solid", fgColor="FFFFFF")
DATA_FILL_EVN = PatternFill("solid", fgColor="F9F9F9")
INPUT_FILL    = PatternFill("solid", fgColor="FFFF99")   # yellow — editable

def _font(bold=False, color="000000", size=12):
    return Font(name="Calibri", bold=bold, color=color, size=size)

_thin = Side(style="thin",   color="CCCCCC")
_med  = Side(style="medium", color="990000")
def _tborder(): return Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
def _mborder(): return Border(left=_med,  right=_med,  top=_med,  bottom=_med)

USD  = '#,##0.00'
USD4 = '#,##0.0000'
PCT  = '0.00%'

COL_WIDTHS = [12, 80, 12, 14, 12, 13, 20, 20, 20]


# ── Source parsing ────────────────────────────────────────────────────────────

def parse_source(path):
    """
    Parse an Oracle pricing calculator export and return a list of category dicts:
      [{"name": str, "skus": [(sku, desc, part_qty, inst_qty, usage_qty, unit_price), ...]}, ...]
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]

    categories = []
    current_cat = None

    for row in ws.iter_rows(values_only=True):
        part = row[0] if len(row) > 0 else None
        desc = row[1] if len(row) > 1 else None

        # Skip header/metadata rows and totals
        if part is None or str(part).strip() == "":
            # Blank Part — may be a category name row
            if desc and str(desc).strip() and str(desc).strip() not in ("Monthly Total",):
                current_cat = {"name": str(desc).strip(), "skus": []}
                categories.append(current_cat)
            continue

        part = str(part).strip()

        # SKU rows: Part starts with 'B' and is alphanumeric
        if part.upper().startswith("B") and part.replace("-", "").replace("_", "").isalnum():
            if current_cat is None:
                current_cat = {"name": "Other", "skus": []}
                categories.append(current_cat)
            try:
                part_qty  = float(row[2]) if len(row) > 2 and row[2] is not None else 0
                inst_qty  = float(row[3]) if len(row) > 3 and row[3] is not None else 1
                usage_qty = float(row[4]) if len(row) > 4 and row[4] is not None else 1
                unit_price = float(row[5]) if len(row) > 5 and row[5] is not None else 0
            except (TypeError, ValueError):
                continue
            current_cat["skus"].append((part, str(desc).strip() if desc else "",
                                        part_qty, inst_qty, usage_qty, unit_price))

    wb.close()
    return [c for c in categories if c["skus"]]  # drop empty categories


# ── Workbook builder ──────────────────────────────────────────────────────────

def build_bom(categories, out_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOM"

    for i, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Row 1 — discount input
    ws.row_dimensions[1].height = 24
    lbl = ws.cell(1, 7, "Discount (%):")
    lbl.font      = _font(bold=True, color="990000", size=12)
    lbl.alignment = Alignment(horizontal="right", vertical="center")

    inp = ws.cell(1, 8, 0)
    inp.number_format = PCT
    inp.fill      = INPUT_FILL
    inp.font      = _font(bold=True, size=12)
    inp.alignment = Alignment(horizontal="center", vertical="center")
    inp.border    = _mborder()

    hint = ws.cell(1, 9, "← decimal  (e.g. 0.15 = 15%)")
    hint.font      = _font(color="808080", size=10)
    hint.alignment = Alignment(horizontal="left", vertical="center")

    # Row 2 — blank spacer
    ws.row_dimensions[2].height = 8

    # Row 3 — column headers
    ws.row_dimensions[3].height = 30
    hdrs = ["SKU", "Description", "Part Qty", "Instance Qty", "Usage Qty",
            "Unit Price", "List Cost / Month", "%DSC Monthly", "List Cost / Year"]
    for col, h in enumerate(hdrs, 1):
        c = ws.cell(3, col, h)
        c.fill      = HEADER_FILL
        c.font      = _font(bold=True, color="FFFFFF", size=12)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = _mborder()

    current_row   = 4
    subtotal_rows = []

    for cat in categories:
        # Category header
        ws.cell(current_row, 1, cat["name"])
        ws.merge_cells(start_row=current_row, start_column=1,
                       end_row=current_row,   end_column=9)
        mc = ws.cell(current_row, 1)
        mc.fill      = CAT_FILL
        mc.font      = _font(bold=True, color="990000", size=12)
        mc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        mc.border    = _mborder()
        ws.row_dimensions[current_row].height = 20
        current_row += 1

        cat_rows = []
        for idx, (sku, desc, pqty, iqty, uqty, uprice) in enumerate(cat["skus"]):
            r    = current_row
            fill = DATA_FILL_ODD if idx % 2 == 0 else DATA_FILL_EVN

            values = [sku, desc, pqty, iqty, uqty, uprice,
                      f"=C{r}*D{r}*E{r}*F{r}",
                      f"=G{r}*(1-{DISCOUNT_CELL})",
                      f"=H{r}*12"]
            fmts   = [None, None, None, None, None, USD4, USD, USD, USD]
            aligns = ["center","left","right","right","right",
                      "right","right","right","right"]

            for col, (val, fmt, aln) in enumerate(zip(values, fmts, aligns), 1):
                c = ws.cell(r, col, val)
                c.fill      = fill
                c.font      = _font(size=12)
                c.alignment = Alignment(horizontal=aln, vertical="center",
                                        wrap_text=(col == 2))
                c.border    = _tborder()
                if fmt:
                    c.number_format = fmt

            ws.row_dimensions[r].height = 18
            cat_rows.append(r)
            current_row += 1

        # Subtotal
        sr = current_row
        ws.cell(sr, 1, "Subtotal")
        ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=6)
        for col in range(1, 10):
            c = ws.cell(sr, col)
            c.fill      = SUB_FILL
            c.font      = _font(bold=True, color="444444", size=12)
            c.border    = _tborder()
            c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws.cell(sr, 7, f"={'+'.join(f'G{r}' for r in cat_rows)}").number_format = USD
        ws.cell(sr, 8, f"={'+'.join(f'H{r}' for r in cat_rows)}").number_format = USD
        ws.cell(sr, 9, f"={'+'.join(f'I{r}' for r in cat_rows)}").number_format = USD
        ws.row_dimensions[sr].height = 18
        subtotal_rows.append(sr)
        current_row += 1

    # Grand total
    tr = current_row
    ws.cell(tr, 1, "TOTAL")
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=6)
    for col in range(1, 10):
        c = ws.cell(tr, col)
        c.fill      = TOTAL_FILL
        c.font      = _font(bold=True, color="FFFFFF", size=12)
        c.border    = _mborder()
        c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    ws.cell(tr, 7, f"={'+'.join(f'G{r}' for r in subtotal_rows)}").number_format = USD
    ws.cell(tr, 8, f"={'+'.join(f'H{r}' for r in subtotal_rows)}").number_format = USD
    ws.cell(tr, 9, f"={'+'.join(f'I{r}' for r in subtotal_rows)}").number_format = USD
    ws.row_dimensions[tr].height = 24

    ws.freeze_panes = "A4"   # keep discount row + spacer + headers visible while scrolling

    wb.save(out_path)


# ── Entry point ───────────────────────────────────────────────────────────────

def process(input_path):
    name = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{name}.xlsx")

    print(f"[Processing] {os.path.basename(input_path)}")
    categories = parse_source(input_path)

    if not categories:
        print("  WARNING: no SKUs found — output not written.")
        return

    sku_count = sum(len(c["skus"]) for c in categories)
    print(f"  {len(categories)} categories, {sku_count} SKUs")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    build_bom(categories, out_path)
    print(f"  Saved → {out_path}")


def main():
    if len(sys.argv) > 1:
        for arg in sys.argv[1:]:
            process(arg)
    else:
        # Auto-glob: any .xlsx in Excel/ that is not already inside CustomerBOM/
        pattern = os.path.join(INPUT_DIR, "*.xlsx")
        found = [p for p in glob.glob(pattern)
                 if "CustomerBOM" not in p and "SAMPLE" not in os.path.basename(p)]
        if not found:
            print(f"No source .xlsx files found in {INPUT_DIR}")
            return
        for path in sorted(found):
            process(path)


if __name__ == "__main__":
    main()
