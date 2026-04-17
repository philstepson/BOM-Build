"""
populate_bom.py

Scrapes SKUs (Column A, starts with 'B') and quantities (Column C) from
Customer-[name].xlsx files and populates the OCI_OptA sheet of the
corresponding Cloud-BOM-[name].xlsm starting at B17 (SKU) and J17 (Qty).

Writes to .xlsm via direct ZIP/XML surgery so drawings, shapes, and VBA
are preserved byte-for-byte — openpyxl is used only for reading source files.
"""

import glob
import os
import re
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

# Correct namespace declarations for Excel-generated worksheet XML.
# Python's ElementTree renames prefixes (mc→ns1, xr→ns2, etc.) and drops
# declarations for namespaces only referenced in attribute values (x14ac, xr2, xr3).
# This breaks mc:Ignorable, which must reference declared namespace prefixes.
# The template below is used to repair any file that was previously processed
# by the old script, and is the authoritative header for future writes.
_CORRECT_NS_ATTRS = (
    'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'mc:Ignorable="x14ac xr xr2 xr3" '
    'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '
    'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
    'xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" '
    'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"'
)

# Canonical prefix for each namespace URI used in Excel-generated worksheets
_NS_URI_TO_PREFIX = {
    "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
    "http://schemas.microsoft.com/office/spreadsheetml/2014/revision": "xr",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing": "xdr",
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main": "x14",
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac": "x14ac",
    "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2": "xr2",
    "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3": "xr3",
}


# When a file was partially repaired (header fixed, body still has nsN: uses),
# we need a fallback to map generated prefix names back to canonical ones.
# ET always encounters these namespaces in the same order for Excel worksheets.
_NS_FALLBACK_MAP = {"ns1": "mc", "ns2": "xr", "ns3": "r", "ns4": "xdr"}


def _repair_worksheet_header(raw_bytes):
    """
    Restore correct Excel namespace declarations if the file was previously
    written by Python's ElementTree (which renames prefixes to ns1, ns2, …
    throughout the entire XML, and drops declarations for prefixes only
    referenced in mc:Ignorable attribute values).
    Also restores the standalone="yes" XML declaration if missing.
    Returns raw_bytes unchanged if no repair is needed.
    """
    text = raw_bytes.decode("utf-8")

    # Fix XML declaration (ET uses single quotes and omits standalone)
    text = re.sub(
        r"<\?xml[^?]*\?>",
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        text,
        count=1,
    )

    # Check whether any generated-prefix patterns remain anywhere in the file.
    # We must check the body too — a file may have had its header already
    # partially repaired while the body still contains nsN: attribute names.
    has_ns_decls = bool(re.search(r'xmlns:ns\d+=', text))
    has_ns_uses = bool(re.search(r'(?<![a-z-])ns\d+:', text))
    if not has_ns_decls and not has_ns_uses:
        return text.encode("utf-8")  # already fully correct

    # Build mapping: generated prefix (ns1, ns2, …) → canonical Excel prefix.
    # Derive from xmlns:nsN="uri" declarations if they are still present;
    # fall back to the known ordering for Excel worksheets otherwise.
    ns_map = dict(_NS_FALLBACK_MAP)  # start with fallback
    for m in re.finditer(r'xmlns:(ns\d+)="([^"]*)"', text):
        gen_prefix, uri = m.group(1), m.group(2)
        ns_map[gen_prefix] = _NS_URI_TO_PREFIX.get(uri, gen_prefix)

    # Replace every nsN: occurrence throughout the entire XML
    # (ET renames prefixes in element/attribute names everywhere, not just the root)
    for gen_prefix in sorted(ns_map, reverse=True):  # longer keys first to avoid partial matches
        canonical = ns_map[gen_prefix]
        text = text.replace(f"xmlns:{gen_prefix}=", f"xmlns:{canonical}=")
        text = text.replace(f"{gen_prefix}:", f"{canonical}:")

    # Rewrite the root element's opening tag with the full set of namespace
    # declarations, adding back any that ET dropped (x14ac, xr2, xr3).
    root_tag_match = re.search(r"<worksheet\b([^>]*)>", text, re.DOTALL)
    if root_tag_match:
        # uid may already be xr:uid (if header was previously repaired) or xr:uid (after rename above)
        uid_match = re.search(r'xr:uid="(\{[^}]+\})"', root_tag_match.group(1))
        uid = uid_match.group(1) if uid_match else ""
        uid_attr = f' xr:uid="{uid}"' if uid else ""
        correct_tag = f"<worksheet {_CORRECT_NS_ATTRS}{uid_attr}>"
        text = text[: root_tag_match.start()] + correct_tag + text[root_tag_match.end() :]

    return text.encode("utf-8")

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


def verify_template_layout(zf, sheet_inner_path):
    """
    Check that the target sheet still has the expected row/column layout.
    Prints a warning (but does not abort) if anything looks different from
    the baseline so you know to review before trusting the output.
    Returns True if all checks pass.
    """
    raw = zf.read(sheet_inner_path)
    root = ET.fromstring(raw)
    sheet_data = root.find(f"{{{NS}}}sheetData")
    if sheet_data is None:
        print("  LAYOUT WARNING: no <sheetData> found in sheet")
        return False

    row_map = {int(r.get("r")): r for r in sheet_data.iter(f"{{{NS}}}row")}
    ok = True

    # 1. Check the header row immediately above the data range
    header_row = row_map.get(SKU_START_ROW - 1)
    if header_row is None:
        print(f"  LAYOUT WARNING: row {SKU_START_ROW - 1} (header) is missing")
        ok = False

    # 2. Check that the first data row has a VLOOKUP formula in column C
    #    referencing column B — confirms SKU column hasn't moved
    first_data_row = row_map.get(SKU_START_ROW)
    if first_data_row is not None:
        c_cell = next(
            (c for c in first_data_row if c.get("r") == f"C{SKU_START_ROW}"), None
        )
        if c_cell is not None:
            formula = c_cell.find(f"{{{NS}}}f")
            if formula is not None and formula.text:
                f_text = formula.text
                if f"B{SKU_START_ROW}" not in f_text or "VLOOKUP" not in f_text.upper():
                    print(
                        f"  LAYOUT WARNING: C{SKU_START_ROW} formula has changed — "
                        f"SKU column may have moved. Formula: {f_text[:80]}"
                    )
                    ok = False
            else:
                print(f"  LAYOUT WARNING: C{SKU_START_ROW} has no formula — layout may have changed")
                ok = False
        else:
            print(f"  LAYOUT WARNING: C{SKU_START_ROW} cell not found — layout may have changed")
            ok = False
    else:
        print(f"  LAYOUT WARNING: row {SKU_START_ROW} not found — data range may have shifted")
        ok = False

    # 3. Confirm the AB column visibility formula is still present on a data row
    ab_found = False
    for rn in range(SKU_START_ROW, min(SKU_START_ROW + 5, SKU_END_ROW + 1)):
        row_elem = row_map.get(rn)
        if row_elem is None:
            continue
        ab_cell = next(
            (c for c in row_elem if c.get("r") == f"{VISIBILITY_COL_LETTER}{rn}"), None
        )
        if ab_cell is not None and ab_cell.find(f"{{{NS}}}f") is not None:
            ab_found = True
            break
    if not ab_found:
        print(
            f"  LAYOUT WARNING: {VISIBILITY_COL_LETTER} column visibility formula not found "
            f"in rows {SKU_START_ROW}–{SKU_START_ROW + 4} — BOM/FPL macro may not work"
        )
        ok = False

    if ok:
        print(f"  Layout check passed: SKU→{SKU_COL_LETTER}, Qty→{QTY_COL_LETTER}, "
              f"data rows {SKU_START_ROW}–{SKU_END_ROW}, visibility→{VISIBILITY_COL_LETTER}")
    return ok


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

    To avoid namespace corruption by Python's ElementTree (which drops
    namespace declarations for prefixes only referenced in attribute values,
    such as x14ac/xr2/xr3 in mc:Ignorable), we preserve everything outside
    <sheetData> verbatim and only parse/modify the sheetData section.
    """
    tmp_path = path + ".tmp"

    with zipfile.ZipFile(path, "r") as zin:
        sheet_inner_path = _sheet_xml_path(zin)
        raw_sheet = zin.read(sheet_inner_path)

        # Repair namespace declarations if the file was previously processed
        # by Python's ElementTree (which mangles prefix names and drops some).
        raw_sheet = _repair_worksheet_header(raw_sheet)

        # --- Split: preserve everything outside <sheetData> verbatim ---
        sd_close_tag = b"</sheetData>"
        # sheetData may or may not have attributes (e.g. xmlns="..." from a prior run)
        sd_open_match = re.search(rb"<sheetData(?:\s[^>]*)?>", raw_sheet)
        sd_end_idx = raw_sheet.find(sd_close_tag)
        if sd_open_match is None or sd_end_idx == -1:
            raise ValueError("Could not locate <sheetData>...</sheetData> in sheet XML")
        sd_start = sd_open_match.start()
        sd_open_end = sd_open_match.end()      # byte offset just after the opening tag
        sd_end = sd_end_idx + len(sd_close_tag)

        before_sd = raw_sheet[:sd_start]
        after_sd = raw_sheet[sd_end:]
        inner_content = raw_sheet[sd_open_end:sd_end_idx]  # rows between the tags

        # Parse ONLY the sheetData section; inject xmlns so ET resolves element names.
        ET.register_namespace("", NS)
        raw_sd = (
            f'<sheetData xmlns="{NS}">'.encode()
            + inner_content
            + sd_close_tag
        )
        sheet_data = ET.fromstring(raw_sd)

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

        # Serialize only the sheetData (no XML declaration; before_sd has the original one)
        new_sd_bytes = ET.tostring(sheet_data, encoding="unicode").encode("utf-8")

        # Reconstruct: original header + new sheetData + original trailer
        new_sheet_xml = before_sd + new_sd_bytes + after_sd

        # --- Repack ZIP, replacing only the sheet XML ---
        # calcChain.xml is excluded and fullCalcOnLoad is set in workbook.xml so
        # Excel performs a full recalculation on open — VLOOKUP results populate
        # immediately and stale cached values from prior runs are cleared.
        wb_xml_path = "xl/workbook.xml"
        raw_wb = zin.read(wb_xml_path).decode("utf-8")
        # Ensure fullCalcOnLoad="1" on the <calcPr> element so Excel recalcs on open
        if "<calcPr" in raw_wb:
            raw_wb = re.sub(
                r'(<calcPr\b[^>]*?)(\s*/?>)',
                lambda m: (
                    m.group(1) + ' fullCalcOnLoad="1"' + m.group(2)
                    if 'fullCalcOnLoad' not in m.group(1)
                    else m.group(0)
                ),
                raw_wb,
            )

        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/calcChain.xml":
                    continue  # dropped — forces Excel to recalc on open
                elif item.filename == sheet_inner_path:
                    zout.writestr(item, new_sheet_xml)
                elif item.filename == wb_xml_path:
                    zout.writestr(item, raw_wb.encode("utf-8"))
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

        # Verify the template layout before writing — catches sheet redesigns early
        with zipfile.ZipFile(target_path, "r") as zf:
            sheet_path = _sheet_xml_path(zf)
            verify_template_layout(zf, sheet_path)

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
