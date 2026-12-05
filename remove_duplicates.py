"""
Remove duplicate rows from an Excel file (keeps header, colors and column widths).

A row is a duplicate when these 6 columns match an earlier row exactly:
  #Chrom (or Chrom), Pos, Ref, Alt, RawScore, PHRED
The header may be written "#Chrom" or "Chrom" (any capitalization). Numbers
compare by value (5 = 5.0) and "chr1" = "1". Ref and Alt are case-sensitive.
The first occurrence is kept.

Usage:
    python3 remove_duplicates.py --input "in.xlsx" --output "out.xlsx"
"""

import argparse
from copy import copy
from pathlib import Path

import openpyxl

import variant_utils as vu


def main(input_file, output_file):
    wb = openpyxl.load_workbook(input_file)
    ws = vu.pick_sheet(wb)

    header = [cell.value for cell in ws[1]]
    header_names = [str(h).strip() if h is not None else "" for h in header]
    print(f"Loaded '{input_file}' -> sheet '{ws.title}' with columns: {header}")
    print(f"Data rows found (excluding header): {ws.max_row - 1}")
    key_idx = vu.require_columns(header_names, label="Input file")  # name -> 0-based column
    used = ", ".join(f"'{header_names[key_idx[n]]}'" for n in vu.KEY_NAMES)
    print(f"Duplicates are checked on: {used}")

    new_ws = wb.create_sheet("temp_dedup")

    # Copy column widths
    for letter, dim in ws.column_dimensions.items():
        new_ws.column_dimensions[letter].width = dim.width

    seen = set()
    out_row = 1
    removed = 0

    for row in ws.iter_rows(min_row=1):
        # Always keep the header (row 1)
        if row[0].row > 1:
            key = vu.row_key([c.value for c in row], key_idx)
            if key in seen:
                removed += 1
                continue
            seen.add(key)

        for c in row:
            new_cell = new_ws.cell(row=out_row, column=c.column, value=c.value)
            if c.has_style:
                new_cell.font = copy(c.font)
                new_cell.fill = copy(c.fill)
                new_cell.border = copy(c.border)
                new_cell.alignment = copy(c.alignment)
                new_cell.number_format = c.number_format
        out_row += 1

    title = ws.title
    wb.remove(ws)
    new_ws.title = title
    wb.move_sheet(new_ws, offset=-(len(wb.sheetnames) - 1))   # data sheet first
    wb.active = 0

    wb.save(output_file)

    print(f"Duplicate rows removed: {removed}")
    print(f"Rows remaining: {new_ws.max_row - 1}")
    print(f"Saved to '{output_file}'")

    vu.cite_output(output_file, "Remove Duplicates", notes=[
        f"Input file: {Path(input_file).name}",
        f"Rows removed as duplicates: {removed}. Duplicates were matched on {used}.",
    ])


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    a = p.parse_args()
    main(a.input, a.output)
