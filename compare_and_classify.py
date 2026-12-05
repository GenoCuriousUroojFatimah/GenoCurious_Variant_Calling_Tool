"""
Compare a file against the standard databank (new bank.xlsx)
and add a "Status" column with the classification code.

MATCHING KEY (all 6 must match):
  #Chrom (or Chrom), Pos, Ref, Alt, RawScore, PHRED
The header may be written "#Chrom" or "Chrom" (any capitalization), and the two
files may use different styles. Numbers compare by value (5 = 5.0), "chr1" = "1",
Ref and Alt are case-sensitive.

Franklin_Classification of the matching standard row is converted to a code:

    Benign -> B | Likely Benign -> LB | VUS -> VUS
    Pathogenic -> P | Likely Pathogenic -> LP

No match in the standard file -> Status is left as NOT_FOUND_LABEL (blank).

Usage:
    python3 compare_and_classify.py --input "file.xlsx" --standard "bank.xlsx" --output "out.xlsx"
"""

import argparse
from pathlib import Path

import openpyxl

import variant_utils as vu

NOT_FOUND_LABEL = ""

CLASSIFICATION_TO_CODE = {
    "benign": "B",
    "likely benign": "LB",
    "vus": "VUS",
    "pathogenic": "P",
    "likely pathogenic": "LP",
}


def get_headers(ws):
    """Header names from row 1 (index 0 = column A)."""
    return [
        "" if ws.cell(row=1, column=c).value is None else str(ws.cell(row=1, column=c).value).strip()
        for c in range(1, ws.max_column + 1)
    ]


def find_classification_column(headers):
    for i, h in enumerate(headers):
        if vu.canon_header(h) == "franklinclassification":
            return i
    raise ValueError("Standard file is missing expected column(s): ['Franklin_Classification']")


def build_standard_lookup(standard_path):
    """Read the standard file and build {key_tuple: Franklin_Classification}."""
    wb = openpyxl.load_workbook(standard_path, data_only=True)
    ws = vu.pick_sheet(wb)
    headers = get_headers(ws)

    key_idx = vu.require_columns(headers, label="Standard file")
    class_idx = find_classification_column(headers)

    lookup = {}
    for values in ws.iter_rows(min_row=2, values_only=True):
        values = list(values)
        classification = values[class_idx] if class_idx < len(values) else None
        lookup[vu.row_key(values, key_idx)] = classification
    return lookup


def classification_to_status(classification):
    if classification is None:
        return NOT_FOUND_LABEL
    code = CLASSIFICATION_TO_CODE.get(str(classification).strip().lower())
    return code if code is not None else str(classification).strip()


def main(input_file, standard_file, output_file):
    standard_lookup = build_standard_lookup(standard_file)
    print(f"Loaded standard file '{standard_file}': {len(standard_lookup)} rows indexed.")

    wb = openpyxl.load_workbook(input_file)
    ws = vu.pick_sheet(wb)
    headers = get_headers(ws)

    key_idx = vu.require_columns(headers, label="Input file")
    used = ", ".join(f"'{headers[key_idx[n]]}'" for n in vu.KEY_NAMES)
    print(f"Matching on: {used}")

    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value="Status")

    matched = 0
    not_found = 0

    for row_idx, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        key = vu.row_key(list(values), key_idx)
        if key in standard_lookup:
            status = classification_to_status(standard_lookup[key])
            matched += 1
        else:
            status = NOT_FOUND_LABEL
            not_found += 1
        ws.cell(row=row_idx, column=status_col, value=status)

    wb.save(output_file)

    print(f"Rows matched to the standard file: {matched}")
    print(f"Rows with no match: {not_found}")
    print(f"Saved to '{output_file}'")

    vu.cite_output(
        output_file, "Compare and Classify",
        refs=["cadd17", "cadd16", "cadd2019", "cadd2014", "franklin", "acmg"],
        notes=[
            f"Input file: {Path(input_file).name}. Standard bank file: {Path(standard_file).name}.",
            f"Matched on {used}. Rows matched: {matched}. Rows without a match: {not_found}.",
            "Status codes (ACMG/AMP terms): B = Benign, LB = Likely benign, VUS = Uncertain significance, "
            "LP = Likely pathogenic, P = Pathogenic. Blank = not in the standard bank.",
            "RawScore and PHRED are CADD scores: cite the CADD paper that matches the CADD version used to make them. "
            "Classifications in the bank come from Franklin.",
        ],
    )


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True)
    p.add_argument("--standard", required=True)
    p.add_argument("--output", required=True)
    a = p.parse_args()
    main(a.input, a.standard, a.output)
