"""
add_migrate_column.py
---------------------
Adds a standardized "Migrate" column (Yes/No dropdown) as the first column
on every sheet of a migration Excel file.

Usage:
    py add_migrate_column.py <input.xlsx>               -> saves <input>_for_customer.xlsx
    py add_migrate_column.py <input.xlsx> <output.xlsx> -> saves to specified path

Rules applied to each sheet:
  - Metadata rows (TESTCONFIG etc.) : left untouched in those cells
  - Header row    : detected automatically; "Migrate" inserted at column A
  - Data rows     : all defaulted to "Yes" with a Yes/No dropdown
"""

import sys
import os
import re
import io
import zipfile
import tempfile
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import column_index_from_string, get_column_letter

# ── Style constants ────────────────────────────────────────────────────────────
HEADER_FILL = PatternFill("solid", fgColor="2E75B6")   # blue
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
YES_FONT    = Font(bold=False, color="375623", size=11) # dark green
CENTER      = Alignment(horizontal="center", vertical="center")
THIN        = Side(style="thin")
THIN_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


METADATA_MARKERS = {
    "TESTCONFIG", "BASEDATA", "TESTDATA", "FNBDATA", "FNBFIELDS",
    "BASE DATA ADDED", "TEST DATA ADDED", "FNB DATA ADDED",
}

# ── Summary sheet constants ─────────────────────────────────────────────────────
SUMMARY_SHEET    = "Summary"
SUMM_TITLE_FONT  = Font(bold=True, color="FFFFFF", size=14)
SUMM_TITLE_FILL  = PatternFill("solid", fgColor="1F3864")
SUMM_HDR_FONT    = Font(bold=True, color="FFFFFF", size=11)
SUMM_HDR_FILL    = PatternFill("solid", fgColor="2E75B6")
SUMM_ALT_FILL    = PatternFill("solid", fgColor="DCE6F1")
SUMM_TOT_FONT    = Font(bold=True, size=11)
SUMM_TOT_FILL    = PatternFill("solid", fgColor="BDD7EE")
SUMM_LEFT        = Alignment(horizontal="left",   vertical="center")
PCT_FMT          = "0.0%"

def find_header_row(ws):
    """
    Return the 1-based row index of the real column header row.

    Primary method: read the row number directly from the Excel table's ref
    (e.g. "A3:CD100" → row 3).  This is 100% reliable regardless of what
    text appears in the metadata rows above.

    Fallback (no tables): scan rows and skip any that contain a numeric value
    (metadata rows always have a count/ID number; header rows do not).
    """
    # ── Primary: use table ref ──────────────────────────────────────────────
    for tbl in ws.tables.values():
        m = re.match(r'[A-Z]+(\d+):', tbl.ref)
        if m:
            return int(m.group(1))

    # ── Fallback: scan rows ─────────────────────────────────────────────────
    for r in range(1, min(ws.max_row + 1, 20)):
        vals = [ws.cell(r, c).value for c in range(1, 6)]
        non_none = [v for v in vals if v is not None]
        if len(non_none) < 2:
            continue
        # Metadata rows always contain a number (table count / record ID)
        if any(isinstance(v, (int, float)) for v in non_none):
            continue
        if any(v in METADATA_MARKERS for v in non_none):
            continue
        return r
    return 1


def _shift_range_ref(ref, delta_col=1):
    """
    Shift a range reference string (e.g. "A3:CD6") right by delta_col columns.
    Returns the shifted reference string.
    """
    m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref)
    if not m:
        return ref
    c1 = get_column_letter(column_index_from_string(m.group(1)) + delta_col)
    c2 = get_column_letter(column_index_from_string(m.group(3)) + delta_col)
    return f"{c1}{m.group(2)}:{c2}{m.group(4)}"


def _fix_table_refs(ws):
    """
    After insert_cols(1), openpyxl does NOT reliably update XML-mapped table
    refs. Manually shift every table's ref (and its autoFilter) right by 1.
    """
    for tbl in ws.tables.values():
        tbl.ref = _shift_range_ref(tbl.ref)
        if tbl.autoFilter and tbl.autoFilter.ref:
            tbl.autoFilter.ref = _shift_range_ref(tbl.autoFilter.ref)


def add_migrate_column(ws):
    """Insert Migrate column at column A on the given worksheet."""
    header_row = find_header_row(ws)
    data_start = header_row + 1
    max_row    = ws.max_row

    # Insert blank column at position 1 — shifts all existing data right
    ws.insert_cols(1)

    # Fix table refs that openpyxl fails to update for XML-mapped tables
    _fix_table_refs(ws)

    # Header cell
    hdr           = ws.cell(row=header_row, column=1)
    hdr.value     = "Migrate"
    hdr.font      = HEADER_FONT
    hdr.fill      = HEADER_FILL
    hdr.alignment = CENTER
    hdr.border    = THIN_BORDER

    # Data cells — default "Yes"
    for r in range(data_start, max_row + 1):
        cell           = ws.cell(row=r, column=1)
        cell.value     = "Yes"
        cell.font      = YES_FONT
        cell.alignment = CENTER
        cell.border    = THIN_BORDER

    # Yes / No dropdown validation
    if max_row >= data_start:
        dv = DataValidation(
            type             = "list",
            formula1         = '"Yes,No"',
            allow_blank      = False,
            showDropDown     = False,   # False = show the dropdown arrow
            showErrorMessage = True,
            errorTitle       = "Invalid value",
            error            = "Please select Yes or No from the dropdown.",
            errorStyle       = "stop",
        )
        dv.sqref = f"A{data_start}:A{max_row}"
        ws.add_data_validation(dv)

    ws.column_dimensions["A"].width = 11


def _patch_output_zip(original_path, output_path):
    """
    openpyxl silently drops several parts of the original xlsx that Excel
    requires: tableSingleCells files, customXml parts, connections.xml,
    xmlMaps.xml, and the sharedStrings.xml it also drops.
    This function reads both zips and writes a corrected output by:
      1. Starting from the openpyxl output (which has all the updated data).
      2. Restoring dropped parts from the original.
      3. Fixing tableSingleCells cell-column refs (+1 since we inserted col 1).
      4. Adding any missing Content_Types entries from the original.
    """
    # ── read both archives ──────────────────────────────────────────────────────
    orig_files = {}
    with zipfile.ZipFile(original_path, 'r') as z:
        for name in z.namelist():
            orig_files[name] = z.read(name)

    out_files = {}
    with zipfile.ZipFile(output_path, 'r') as z:
        for name in z.namelist():
            out_files[name] = z.read(name)

    merged = dict(out_files)

    # ── restore files openpyxl dropped ─────────────────────────────────────────
    RESTORE_PREFIXES = (
        "customXml/",
        "xl/connections.xml",
        "xl/xmlMaps.xml",
    )
    for name, data in orig_files.items():
        dropped = any(name.startswith(p) or name == p for p in RESTORE_PREFIXES)
        if dropped and name not in merged:
            merged[name] = data

    # ── restore & fix tableSingleCells (shift cell column by +1) ───────────────
    def _shift_col_in_cell_ref(m):
        col_letters, row_digits = m.group(1), m.group(2)
        new_idx = column_index_from_string(col_letters) + 1
        return f'r="{get_column_letter(new_idx)}{row_digits}"'

    for name, data in orig_files.items():
        if "tableSingleCells" in name:
            xml = data.decode("utf-8")
            xml = re.sub(r'r="([A-Z]+)(\d+)"', _shift_col_in_cell_ref, xml)
            merged[name] = xml.encode("utf-8")

    # ── merge Content_Types.xml ─────────────────────────────────────────────────
    # Pull PartName values present in original but missing from output and add them.
    orig_ct  = orig_files.get("[Content_Types].xml", b"").decode("utf-8")
    out_ct   = out_files.get("[Content_Types].xml",  b"").decode("utf-8")

    orig_parts = set(re.findall(r'PartName="(/[^"]+)"', orig_ct))
    out_parts  = set(re.findall(r'PartName="(/[^"]+)"', out_ct))
    missing_parts = orig_parts - out_parts

    if missing_parts:
        # Extract full Override elements for missing parts
        extra_overrides = []
        for part in missing_parts:
            pat = re.escape(f'PartName="{part}"')
            m = re.search(r'<Override[^>]*' + pat + r'[^>]*/>', orig_ct)
            if m:
                extra_overrides.append(m.group(0))
        if extra_overrides:
            out_ct = out_ct.replace("</Types>", "\n".join(extra_overrides) + "</Types>")
            merged["[Content_Types].xml"] = out_ct.encode("utf-8")

    # ── restore connections / xmlMaps in workbook.xml.rels ─────────────────────
    # Tables carry tableType="xml" + connectionId which requires connections.xml
    # to be reachable via the workbook relationship graph.  openpyxl drops these
    # rels on save, so we copy them back from the original.
    WB_RELS_KEY = "xl/_rels/workbook.xml.rels"
    RESTORE_WB_REL_TYPES = [
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/xmlMaps",
    ]
    orig_wb_rels_xml = orig_files.get(WB_RELS_KEY, b"").decode("utf-8")
    out_wb_rels_xml  = merged.get(WB_RELS_KEY, b"").decode("utf-8")

    if orig_wb_rels_xml and out_wb_rels_xml:
        # Find highest existing numeric rId in the output rels
        used_rids = {int(n) for n in re.findall(r'Id="rId(\d+)"', out_wb_rels_xml)}
        next_rid  = max(used_rids) + 1 if used_rids else 200

        added = False
        for rel_type in RESTORE_WB_REL_TYPES:
            if rel_type in out_wb_rels_xml:
                continue  # already present
            m = re.search(
                r'<Relationship\b[^>]+Type="' + re.escape(rel_type) + r'"[^>]*/>', orig_wb_rels_xml
            )
            if not m:
                continue
            # Grab the Target from the original entry, assign a fresh rId
            tgt_m = re.search(r'Target="([^"]+)"', m.group(0))
            if not tgt_m:
                continue
            target = tgt_m.group(1)
            new_rel = (
                f'<Relationship Id="rId{next_rid}" '
                f'Type="{rel_type}" '
                f'Target="{target}"/>'
            )
            out_wb_rels_xml = out_wb_rels_xml.replace("</Relationships>", new_rel + "</Relationships>")
            next_rid += 1
            added = True

        if added:
            merged[WB_RELS_KEY] = out_wb_rels_xml.encode("utf-8")

    # ── write merged zip ────────────────────────────────────────────────────────
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for name in sorted(merged):
            z.writestr(name, merged[name])

    with open(output_path, 'wb') as f:
        f.write(buf.getvalue())


def _esc_sheet(name):
    """Quote a sheet name for safe use inside a formula."""
    return "'" + name.replace("'", "''") + "'"


def build_summary_sheet(wb):
    """
    Create (or replace) a Summary sheet at position 0 with live COUNTIF
    formulas — totals update automatically as the user changes Migrate values.
    """
    if SUMMARY_SHEET in wb.sheetnames:
        del wb[SUMMARY_SHEET]
    ws = wb.create_sheet(SUMMARY_SHEET, 0)

    data_sheets = [s for s in wb.sheetnames if s not in (SUMMARY_SHEET, "LEGEND")]

    # ── Title ──────────────────────────────────────────────────────────────────
    ws.merge_cells("A1:G1")
    t = ws.cell(1, 1, "Migration Summary")
    t.font = SUMM_TITLE_FONT; t.fill = SUMM_TITLE_FILL; t.alignment = CENTER
    ws.row_dimensions[1].height = 24

    # ── Headers ────────────────────────────────────────────────────────────────
    for c, h in enumerate(["#", "Sheet / Table", "Total Records",
                            "Migrate: Yes", "Migrate: No", "% Yes"], 1):
        cell = ws.cell(2, c, h)
        cell.font = SUMM_HDR_FONT; cell.fill = SUMM_HDR_FILL
        cell.alignment = CENTER; cell.border = THIN_BORDER
    ws.row_dimensions[2].height = 18

    # ── Data rows (one per sheet, all formulas) ────────────────────────────────
    DR = 3                          # first data row in summary
    for i, sname in enumerate(data_sheets):
        r      = DR + i
        sq     = _esc_sheet(sname)
        rng    = f"{sq}!$A$4:$A$1048576"
        alt    = SUMM_ALT_FILL if i % 2 == 0 else PatternFill()

        row_data = [
            (1, i + 1,                              CENTER,    None),
            (2, sname,                              SUMM_LEFT, None),
            (3, f"=COUNTA({rng})",                  CENTER,    None),
            (4, f'=COUNTIF({rng},"Yes")',           CENTER,    None),
            (5, f'=COUNTIF({rng},"No")',            CENTER,    None),
            (6, f"=IF(C{r}>0,D{r}/C{r},0)",        CENTER,    PCT_FMT),
        ]
        for c, v, align, fmt in row_data:
            cell = ws.cell(r, c, v)
            cell.alignment = align; cell.border = THIN_BORDER
            if alt.fill_type:
                cell.fill = alt
            if fmt:
                cell.number_format = fmt

    # ── Totals row ─────────────────────────────────────────────────────────────
    n  = len(data_sheets)
    tr = DR + n
    ws.cell(tr, 1, "TOTAL").font = SUMM_TOT_FONT
    for c in range(1, 7):
        cell = ws.cell(tr, c)
        cell.font = SUMM_TOT_FONT; cell.fill = SUMM_TOT_FILL
        cell.alignment = CENTER;   cell.border = THIN_BORDER
    ws.cell(tr, 3, f"=SUM(C{DR}:C{tr-1})")
    ws.cell(tr, 4, f"=SUM(D{DR}:D{tr-1})")
    ws.cell(tr, 5, f"=SUM(E{DR}:E{tr-1})")
    pct = ws.cell(tr, 6, f"=IF(C{tr}>0,D{tr}/C{tr},0)")
    pct.number_format = PCT_FMT
    ws.cell(tr, 1, "TOTAL")

    # ── Column widths / freeze ─────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 13
    ws.column_dimensions["F"].width = 10
    ws.freeze_panes = "A3"

    print(f"  [Summary] sheet built ({n} tables)")


def process_file(input_path, output_path):
    input_path  = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)
    same_file   = (input_path == output_path)

    if same_file:
        # Cannot patch in-place (patching reads the original); save cleanly instead.
        print(f"Note: output is same as input — saving clean copy (no XML patch).")

    print(f"Loading: {input_path}")
    wb = openpyxl.load_workbook(input_path)

    sheets_to_delete = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        header_row = find_header_row(ws)
        data_start = header_row + 1
        data_rows  = max(0, ws.max_row - header_row)

        if ws.cell(header_row, 1).value == "Migrate":
            print(f"  [{sheet_name}] Already has Migrate column — skipped")
            continue

        # Check whether any data row has at least one non-empty cell.
        # Sheets where every data row is blank have nothing to migrate → remove them.
        has_data = False
        for r in range(data_start, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if val is not None and str(val).strip() != "":
                    has_data = True
                    break
            if has_data:
                break

        if not has_data:
            sheets_to_delete.append(sheet_name)
            print(f"  [{sheet_name}] No data rows — sheet removed")
            continue

        add_migrate_column(ws)
        print(f"  [{sheet_name}] Migrate column added  (header row {header_row}, {data_rows} data rows)")

    for sheet_name in sheets_to_delete:
        del wb[sheet_name]

    build_summary_sheet(wb)

    # Ensure output directory exists
    out_dir = os.path.dirname(output_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    if same_file:
        # In-place: just save cleanly — no patching (patching needs original intact)
        wb.save(output_path)
    else:
        # Save to a temp file first, then patch it
        tmp_path = output_path + ".tmp.xlsx"
        wb.save(tmp_path)

        print("Patching output (restoring XML parts dropped by openpyxl)...")
        _patch_output_zip(input_path, tmp_path)

        # Replace final output
        if os.path.exists(output_path):
            os.remove(output_path)
        os.rename(tmp_path, output_path)

    print(f"\nSaved -> {output_path}")


def main():
    if len(sys.argv) < 2:
        print("Usage: py add_migrate_column.py <input.xlsx> [output.xlsx]")
        sys.exit(1)

    input_path = sys.argv[1]
    if not os.path.exists(input_path):
        print(f"File not found: {input_path}")
        sys.exit(1)

    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        base, ext   = os.path.splitext(input_path)
        output_path = f"{base}_for_customer{ext}"

    process_file(input_path, output_path)


if __name__ == "__main__":
    main()
