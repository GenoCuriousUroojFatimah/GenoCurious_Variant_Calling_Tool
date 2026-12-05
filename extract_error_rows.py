"""
extract_error_rows.py

Extracts all rows where the "Franklin_Classification" column equals
"Error / Not found" from an input .xlsx file and saves them into a
new .xlsx file.

Usage:
    python3 extract_error_rows.py --input "file.xlsx" [--output "file_errors.xlsx"]
"""

import argparse
from pathlib import Path

import openpyxl

import variant_utils as vu

# The column header that holds the classification we're filtering on.
TARGET_COLUMN_NAME = "Franklin_Classification"

# The exact value that marks a row as an error row.
TARGET_VALUE = "Error / Not found"


def extract_error_rows(input_path, output_path=None):
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Could not find file: {input_path}")

    if output_path:
        output_path = Path(output_path)
    else:
        output_path = input_path.with_name(input_path.stem + "_errors.xlsx")

    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = vu.pick_sheet(wb)

    # Read header row and find the target column index.
    headers = [cell.value for cell in ws[1]]
    if TARGET_COLUMN_NAME not in headers:
        raise ValueError(
            f'Column "{TARGET_COLUMN_NAME}" not found in headers: {headers}'
        )
    target_col_idx = headers.index(TARGET_COLUMN_NAME)  # 0-based

    # Build a new workbook for the extracted rows.
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "Errors"
    out_ws.append(headers)

    match_count = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[target_col_idx] == TARGET_VALUE:
            out_ws.append(row)
            match_count += 1

    out_wb.save(output_path)
    print(f"Scanned rows and found {match_count} matching '{TARGET_VALUE}' rows.")
    print(f"Saved to: {output_path}")
    vu.cite_output(output_path, "Extract Error Rows", refs=["franklin", "acmg"], notes=[
        f"Input file: {input_path.name}",
        f"{match_count} row(s) with Franklin_Classification = '{TARGET_VALUE}' were extracted so they can be run again.",
    ])
    return str(output_path)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True)
    p.add_argument("--output", default=None)
    a = p.parse_args()
    extract_error_rows(a.input, a.output)
