"""
extract_non_error_rows.py

Extracts all rows where the "Franklin_Classification" column is NOT
"Error / Not found" from an input .xlsx file and saves them into a
new .xlsx file, PRESERVING each cell's formatting (fill color, font
color, bold, borders, etc.).

Usage:
    python3 extract_non_error_rows.py --input "file.xlsx" [--output "file_non_errors.xlsx"]
"""

import argparse
from copy import copy
from pathlib import Path

import openpyxl

import variant_utils as vu

# The column header that holds the classification we're filtering on.
TARGET_COLUMN_NAME = "Franklin_Classification"

# The exact value we want to EXCLUDE from the output.
EXCLUDE_VALUE = "Error / Not found"


def copy_cell_style(src_cell, dst_cell):
    """Copy font, fill, border, alignment, and number format."""
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)


def extract_non_error_rows(input_path, output_path=None):
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Could not find file: {input_path}")

    if output_path:
        output_path = Path(output_path)
    else:
        output_path = input_path.with_name(input_path.stem + "_non_errors.xlsx")

    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = vu.pick_sheet(wb)

    # Read header row and find the target column index (0-based).
    headers = [cell.value for cell in ws[1]]
    if TARGET_COLUMN_NAME not in headers:
        raise ValueError(
            f'Column "{TARGET_COLUMN_NAME}" not found in headers: {headers}'
        )
    target_col_idx = headers.index(TARGET_COLUMN_NAME)

    # Build a new workbook for the kept rows.
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "Non-Errors"

    # Copy header row (values + styles).
    for col_idx, src_cell in enumerate(ws[1], start=1):
        dst_cell = out_ws.cell(row=1, column=col_idx, value=src_cell.value)
        copy_cell_style(src_cell, dst_cell)

    # Copy column widths so the output looks the same.
    for col_letter, dim in ws.column_dimensions.items():
        out_ws.column_dimensions[col_letter].width = dim.width

    kept_count = 0
    skipped_count = 0
    out_row_idx = 2

    for src_row in ws.iter_rows(min_row=2):
        classification_value = src_row[target_col_idx].value
        if classification_value == EXCLUDE_VALUE:
            skipped_count += 1
            continue

        for col_idx, src_cell in enumerate(src_row, start=1):
            dst_cell = out_ws.cell(
                row=out_row_idx, column=col_idx, value=src_cell.value
            )
            copy_cell_style(src_cell, dst_cell)

        out_row_idx += 1
        kept_count += 1

    out_wb.save(output_path)
    print(f"Kept {kept_count} rows, excluded {skipped_count} '{EXCLUDE_VALUE}' rows.")
    print("Colors and formatting preserved.")
    print(f"Saved to: {output_path}")
    vu.cite_output(output_path, "Remove Error Rows", refs=["franklin", "acmg"], notes=[
        f"Input file: {input_path.name}",
        f"{skipped_count} row(s) with Franklin_Classification = '{EXCLUDE_VALUE}' were removed; {kept_count} row(s) kept.",
    ])
    return str(output_path)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True)
    p.add_argument("--output", default=None)
    a = p.parse_args()
    extract_non_error_rows(a.input, a.output)
