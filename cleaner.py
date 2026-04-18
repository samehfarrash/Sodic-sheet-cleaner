#!/usr/bin/env python3
"""
SODIC Availability Report Cleaner
Cleans a raw Salesforce-exported Excel file into a structured, formatted table.

Usage:
    python cleaner.py <input.xlsx> [output.xlsx]
"""

import sys
import os
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:
    print("Missing dependency. Run:  pip install openpyxl")
    sys.exit(1)


def _row_text(ws, r: int) -> str:
    return " ".join(str(ws.cell(row=r, column=c).value or "") for c in range(1, ws.max_column + 1))


def clean_sodic_report(input_path: str, output_path: str | None = None) -> str:
    if output_path is None:
        p = Path(input_path)
        output_path = str(p.parent / f"{p.stem}_cleaned{p.suffix}")

    print(f"Loading: {input_path}")
    wb = openpyxl.load_workbook(input_path)
    ws = wb.active

    # ── Step 1: Find the true header row ─────────────────────────────────────
    header_row = None
    for row in ws.iter_rows():
        for cell in row:
            if "Project Name" in str(cell.value or ""):
                header_row = cell.row
                break
        if header_row:
            break

    if not header_row:
        raise ValueError("Could not find a row containing 'Project Name'. Check the file.")
    print(f"Header row: {header_row}")

    # ── Steps 2–4: Collect every row to delete ───────────────────────────────
    rows_to_delete: set[int] = set()

    for r in range(1, ws.max_row + 1):
        col_a = str(ws.cell(row=r, column=1).value or "").strip()
        col_b = str(ws.cell(row=r, column=2).value or "").strip()
        col_c = str(ws.cell(row=r, column=3).value or "").strip()

        # Metadata rows above the header
        if r < header_row:
            rows_to_delete.add(r)
            continue

        # Subtotal row
        if col_b == "Subtotal" and col_c == "Sum":
            rows_to_delete.add(r)
            continue

        # Count row
        if col_b == "" and col_c == "Count":
            rows_to_delete.add(r)
            continue

        # Grand total rows (col A = "Total" or col B = "Sum" in footer)
        if col_a == "Total":
            rows_to_delete.add(r)
            continue

        # Confidential / Copyright footer rows
        text = _row_text(ws, r)
        if "Confidential" in text or "Copyright" in text:
            rows_to_delete.add(r)
            continue

    print(f"Deleting {len(rows_to_delete)} junk rows (metadata / subtotals / footers)…")
    for r in sorted(rows_to_delete, reverse=True):  # bottom-to-top to avoid index drift
        ws.delete_rows(r)

    # ── Step 5: Delete blank leading column A ────────────────────────────────
    col_a_vals = [ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)]
    if all(v is None or str(v).strip() == "" for v in col_a_vals):
        ws.delete_cols(1)
        print("Removed blank leading column A.")

    # Delete trailing empty columns
    while ws.max_column > 0:
        last_col = ws.max_column
        vals = [ws.cell(row=r, column=last_col).value for r in range(1, ws.max_row + 1)]
        if all(v is None or str(v).strip() == "" for v in vals):
            ws.delete_cols(last_col)
        else:
            break

    # Delete trailing blank rows
    while ws.max_row > 1:
        last_row = ws.max_row
        vals = [ws.cell(row=last_row, column=c).value for c in range(1, ws.max_column + 1)]
        if all(v is None or str(v).strip() == "" for v in vals):
            ws.delete_rows(last_row)
        else:
            break

    # ── Step 6: Fill Project Name down ───────────────────────────────────────
    last_project = None
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if val and str(val).strip():
            last_project = str(val).strip()
            ws.cell(row=r, column=1).value = last_project  # normalise
        elif last_project:
            ws.cell(row=r, column=1).value = last_project
    print("Filled Project Name down.")

    # ── Step 7: Clean header labels ──────────────────────────────────────────
    for cell in ws[1]:
        if cell.value:
            cell.value = str(cell.value).replace("↓", "").strip()

    # ── Step 8: Format as Excel Table ────────────────────────────────────────
    max_row = ws.max_row
    max_col = ws.max_column
    last_col_letter = get_column_letter(max_col)
    table_ref = f"A1:{last_col_letter}{max_row}"

    # Remove any existing tables to avoid name conflicts
    ws._tables.clear()

    tbl = Table(displayName="SODICAvailability", ref=table_ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)

    # Bold headers
    for cell in ws[1]:
        cell.font = Font(bold=True)

    # Auto-fit column widths (approximate — Excel will refine on open)
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        best = max(
            (len(str(c.value)) for c in col_cells if c.value is not None),
            default=8,
        )
        ws.column_dimensions[col_letter].width = min(best + 2, 50)

    # Freeze header row
    ws.freeze_panes = "A2"

    # ── Report ────────────────────────────────────────────────────────────────
    data_rows = max_row - 1
    projects = sorted({
        str(ws.cell(row=r, column=1).value).strip()
        for r in range(2, max_row + 1)
        if ws.cell(row=r, column=1).value
    })

    print(f"\n✓ Done:")
    print(f"  Data rows : {data_rows}")
    print(f"  Columns   : {max_col}  (A → {last_col_letter})")
    print(f"  Projects  : {len(projects)}")
    for name in projects:
        print(f"    • {name}")

    wb.save(output_path)
    print(f"\nSaved → {output_path}")
    return output_path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python cleaner.py <input.xlsx> [output.xlsx]")
        sys.exit(1)

    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else None

    if not os.path.exists(src):
        print(f"File not found: {src}")
        sys.exit(1)

    clean_sodic_report(src, dst)
