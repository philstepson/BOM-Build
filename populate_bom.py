"""
populate_bom.py

Scrapes SKUs (Column A, starts with 'B') and quantities (Column C) from
Customer-[name].xlsx files and populates the OCI_OptA sheet of the
corresponding Cloud-BOM-[name].xlsm starting at B17 (SKU) and J17 (Qty).

Writes to .xlsm via direct ZIP/XML surgery so drawings, shapes, and VBA
are preserved byte-for-byte — openpyxl is used only for reading source files.
"""

import glob
import io
import os
import shutil
import zipfile
from xml.etree import ElementTree as ET

import openpyxl

CUSTOMER_DIR = os.path.join(os.path.dirname(__file__), "Excel", "CustomerBOM")
SKU_START_ROW = 17
SKU_END_ROW = 81
SKU_COL_IDX = 2   # Column B  (1-based)
QTY_COL_IDX = 10  # Column J  (1-based)
TARGET_SHEET = "OCI_OptA"

# Excel XML namespace
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", NS)

# Map 1-based column index → Excel letter(s)
def col_letter(n):
    letters = ""
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters

SKU_COL_LETTER = col_letter(SKU_COL_IDX)   # "B"
QTY_COL_LETTER = col_letter(QTY_COL_IDX)   # "J"
VISIBILITY_COL_LETTER = "AB"  # col 28 — BOM/FPL macro reads this: "ROW"=visible, "BLANK"=hidden


def scrape_source(path):
    """Return list of (sku, qty) from the first sheet of a Customer-*.xlsx file."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    pairs = []
    for row in ws.iter_rows(values_only=True):
        sku = row[0] if len(row) > 0 else None
        qty = row[2] if len(row) > 2 else None
        if (
            isinstance(sku, str)
            and sku.upper().startswith("B")
            and sku.replace("-", "").replace("_", "").isalnum()
            and qty is not None
        ):
            try:
                pairs.append((sku, float(qty)))
            except (TypeError, ValueError):
                pass
    wb.close()
    return pairs


def _sheet_xml_path(zf):
    """Return the zip-internal path for TARGET_SHEET (e.g. 'xl/worksheets/sheet3.xml')."""
    # Read workbook.xml to find the rId for TARGET_SHEET
    wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
    sheet_elem = None
    for s in wb_xml.iter(f"{{{NS}}}sheet"):
        if s.get("name") == TARGET_SHEET:
            sheet_elem = s
            break
    if sheet_elem is None:
        available = [s.get("name") for s in wb_xml.iter(f"{{{NS}}}sheet")]
        raise ValueError(f"Sheet '{TARGET_SHEET}' not found. Available: {available}")

    r_id = sheet_elem.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")

    # Read xl/_rels/workbook.xml.rels to map rId → target file
    rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    for rel in rels_xml.iter(f"{{{rel_ns}}}Relationship"):
        if rel.get("Id") == r_id:
            target = rel.get("Target")
            # Strip leading slash (absolute zip paths like /xl/worksheets/sheet1.xml)
            target = target.lstrip("/")
            # If still relative (e.g. worksheets/sheet1.xml), prepend xl/
            if not target.startswith("xl/"):
                target = "xl/" + target
            return target

    raise ValueError(f"Could not resolve rId '{r_id}' for sheet '{TARGET_SHEET}'")


def _cell_ref(col_letter, row):
    return f"{col_letter}{row}"


def _set_ab_cache(row_elem, row_num, value):
    """Set the cached <v> text on the AB cell in row_elem, preserving its formula."""
    ab_ref = f"{VISIBILITY_COL_LETTER}{row_num}"
    for cell in row_elem:
        if cell.get("r") == ab_ref:
            cell.set("t", "str")
            v = cell.find(f"{{{NS}}}v")
            if v is None:
                v = ET.SubElement(cell, f"{{{NS}}}v")
            v.text = value
            return
    # AB cell not present — create a minimal one with just the cached value (no formula)
    cell = ET.SubElement(row_elem, f"{{{NS}}}c")
    cell.set("r", ab_ref)
    cell.set("t", "str")
    v = ET.SubElement(cell, f"{{{NS}}}v")
    v.text = value


def populate_target(path, pairs):
    """Write SKU/qty pairs into OCI_OptA via ZIP/XML surgery.

    Every byte of the .xlsm that is not the target sheet XML is copied
    verbatim, so drawings, shapes, VBA, and all other content are preserved.
    """
    tmp_path = path + ".tmp"

    with zipfile.ZipFile(path, "r") as zin:
        sheet_inner_path = _sheet_xml_path(zin)
        raw_sheet = zin.read(sheet_inner_path)

        # --- Parse and edit the sheet XML ---
        ET.register_namespace("", NS)
        # Preserve all namespaces by parsing with full namespace awareness
        root = ET.fromstring(raw_sheet)

        sheet_data = root.find(f"{{{NS}}}sheetData")
        if sheet_data is None:
            raise ValueError("No <sheetData> element found in sheet XML")

        # Build lookup: row_number → <row> element
        row_map = {int(r.get("r")): r for r in sheet_data.iter(f"{{{NS}}}row")}

        # Unhide all rows in the data range so data is visible regardless of
        # which macro view was active when the file was last saved.
        for row_num, row_elem in row_map.items():
            if SKU_START_ROW <= row_num <= SKU_END_ROW:
                row_elem.attrib.pop("hidden", None)

        # Clear B, J, and AB cached value for rows 17–81 unconditionally.
        # AB is the visibility flag read by the BOM/FPL macros:
        #   "ROW" → row visible in My BOM view; "BLANK" → row hidden.
        # We stamp AB directly so the macro sees the correct value immediately,
        # without waiting for Excel to recalculate the formula.
        clear_cols = {SKU_COL_LETTER, QTY_COL_LETTER, VISIBILITY_COL_LETTER}
        for row_num, row_elem in list(row_map.items()):
            if not (SKU_START_ROW <= row_num <= SKU_END_ROW):
                continue
            for cell in list(row_elem):
                ref = cell.get("r", "")
                col = "".join(c for c in ref if c.isalpha())
                if col in clear_cols:
                    if col == VISIBILITY_COL_LETTER:
                        # Keep the formula; only reset the cached value to "BLANK"
                        v = cell.find(f"{{{NS}}}v")
                        if v is not None:
                            v.text = "BLANK"
                        cell.set("t", "str")
                    else:
                        row_elem.remove(cell)

        # Write new pairs, stamping AB="ROW" so the BOM macro shows the row immediately
        for i, (sku, qty) in enumerate(pairs):
            row_num = SKU_START_ROW + i

            if row_num not in row_map:
                row_elem = ET.SubElement(sheet_data, f"{{{NS}}}row")
                row_elem.set("r", str(row_num))
                row_map[row_num] = row_elem
            else:
                row_elem = row_map[row_num]

            # SKU cell (string type)
            sku_cell = ET.SubElement(row_elem, f"{{{NS}}}c")
            sku_cell.set("r", _cell_ref(SKU_COL_LETTER, row_num))
            sku_cell.set("t", "inlineStr")
            is_elem = ET.SubElement(sku_cell, f"{{{NS}}}is")
            t_elem = ET.SubElement(is_elem, f"{{{NS}}}t")
            t_elem.text = sku

            # Qty cell (number)
            qty_cell = ET.SubElement(row_elem, f"{{{NS}}}c")
            qty_cell.set("r", _cell_ref(QTY_COL_LETTER, row_num))
            v_elem = ET.SubElement(qty_cell, f"{{{NS}}}v")
            v_elem.text = str(int(qty) if qty == int(qty) else qty)

            # Stamp AB cached value to "ROW" so the BOM macro sees it immediately
            _set_ab_cache(row_elem, row_num, "ROW")

        # Sort rows by row number (Excel requires rows in order)
        rows = sorted(sheet_data.findall(f"{{{NS}}}row"), key=lambda r: int(r.get("r")))
        for r in list(sheet_data):
            sheet_data.remove(r)
        for r in rows:
            # Sort cells within each row by column
            cells = sorted(r.findall(f"{{{NS}}}c"),
                           key=lambda c: _col_sort_key(c.get("r", "")))
            for c in list(r):
                r.remove(c)
            for c in cells:
                r.append(c)
            sheet_data.append(r)

        new_sheet_xml = ET.tostring(root, xml_declaration=True, encoding="UTF-8")

        # --- Repack ZIP, replacing only the sheet XML ---
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == sheet_inner_path:
                    zout.writestr(item, new_sheet_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))

    # Atomically replace original
    shutil.move(tmp_path, path)


def _col_sort_key(ref):
    """Convert a cell reference like 'B17' into a sortable (col_letters, row_num) tuple."""
    col = "".join(c for c in ref if c.isalpha())
    row = int("".join(c for c in ref if c.isdigit()) or 0)
    # Pad column letters so single-letter cols sort before double-letter
    return (len(col), col, row)


def main():
    pattern = os.path.join(CUSTOMER_DIR, "Customer-*.xlsx")
    source_files = glob.glob(pattern)

    if not source_files:
        print(f"No Customer-*.xlsx files found in:\n  {CUSTOMER_DIR}")
        return

    processed = 0
    for src_path in sorted(source_files):
        basename = os.path.basename(src_path)
        customer_name = basename[len("Customer-"):-len(".xlsx")]
        target_filename = f"Cloud-BOM-{customer_name}.xlsm"
        target_path = os.path.join(CUSTOMER_DIR, target_filename)

        if not os.path.exists(target_path):
            print(f"[SKIP] {basename} — no matching {target_filename} found")
            continue

        print(f"[Processing] {basename} -> {target_filename}")
        pairs = scrape_source(src_path)

        if not pairs:
            print(f"  WARNING: No valid SKUs found in {basename}")
            continue

        print(f"  Found {len(pairs)} SKU(s): {[p[0] for p in pairs]}")
        populate_target(target_path, pairs)
        print(f"  Written to '{TARGET_SHEET}' starting at B{SKU_START_ROW}/J{SKU_START_ROW}")
        processed += 1

    print(f"\nDone. {processed}/{len(source_files)} file(s) processed.")


if __name__ == "__main__":
    main()
