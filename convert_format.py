"""
convert_format.py

Converts variant files between formats. The conversion is chosen by the file
names, so one script covers both Lab Tools converters:

    .vcf / .vcf.gz  ->  .csv     VCF to CSV  (all columns, '##' header lines removed,
                                 the '#CHROM' line becomes the CSV header)
    .csv / .tsv / .txt -> .xlsx  CSV to Excel (number-looking text becomes real
                                 numbers so Excel can sort it; Chrom stays text)

Also works for .vcf -> .xlsx and .xlsx -> .csv.

Notes
  * VCF rows are copied as they are. Rows with several ALT alleles ("A,G") are
    NOT split here (the CADD tool splits them when it scores).
  * Excel sheets hold at most 1,048,575 data rows.

Usage:
    py convert_format.py --input "in.vcf" --output "out.csv"
    py convert_format.py --input "in.csv" --output "out.xlsx"
    py convert_format.py          (no arguments: Windows file dialogs open)
"""

import argparse
import sys
from pathlib import Path

import variant_utils as vu


def kind(path):
    low = str(path).lower()
    if low.endswith((".vcf", ".vcf.gz")):
        return "VCF"
    if low.endswith((".xlsx", ".xlsm")):
        return "Excel"
    if low.endswith(".csv"):
        return "CSV"
    if low.endswith((".tsv", ".txt")):
        return "text table"
    return "unknown"


def convert(input_path, output_path, keep_text=False):
    input_path, output_path = Path(input_path), Path(output_path)
    if not input_path.is_file():
        print(f"ERROR: input file not found: {input_path}", flush=True)
        return 1
    if output_path.resolve() == input_path.resolve():
        print("ERROR: the output file must be different from the input file.", flush=True)
        return 1
    if output_path.suffix.lower() not in (".csv", ".xlsx"):
        print("ERROR: the output file name must end in .csv or .xlsx", flush=True)
        return 1
    if kind(input_path) == "unknown":
        print(f"ERROR: unsupported input type '{input_path.suffix}'. Use .vcf, .csv, .tsv, .txt or .xlsx.", flush=True)
        return 1

    print(f"Reading {kind(input_path)} file: {input_path.name}", flush=True)
    try:
        headers, rows = vu.read_table(input_path)
    except Exception as e:
        print(f"ERROR: could not read the input file: {e}", flush=True)
        return 1
    if not headers:
        print("ERROR: the input file is empty.", flush=True)
        return 1
    print(f"Found {len(rows)} data rows and {len(headers)} columns.", flush=True)

    if kind(input_path) == "VCF":
        found, _ = vu.find_columns(headers, ["alt"])
        if "alt" in found:
            multi = sum(1 for r in rows if "," in str(r[found["alt"]]))
            if multi:
                print(f"Note: {multi} row(s) have several ALT alleles (A,G). They are kept as they are.", flush=True)

    try:
        n = vu.write_table(output_path, headers, rows, convert_numbers=not keep_text)
    except Exception as e:
        print(f"ERROR: could not write the output file: {e}", flush=True)
        return 1

    print(f"Converted {n} rows.", flush=True)
    vu.cite_output(output_path, "Format conversion", csv_sidecar=False, notes=[
        f"Converted from {kind(input_path)} file '{input_path.name}' to {kind(output_path)}. No values were changed."
        + (" Number-looking text was saved as real numbers." if (output_path.suffix.lower() == ".xlsx" and not keep_text) else "")])
    print(f"Done! File saved to {output_path}", flush=True)
    return 0


def main():
    p = argparse.ArgumentParser(description="Convert VCF -> CSV and CSV -> XLSX.")
    p.add_argument("--input", default=None)
    p.add_argument("--output", default=None)
    p.add_argument("--keep-text", action="store_true",
                   help="CSV -> XLSX only: keep every cell as text (no number conversion)")
    a = p.parse_args()

    interactive = not a.input
    if interactive:
        a.input, a.output = vu.browse_input_output(
            "Choose the file to convert",
            [("VCF / CSV files", "*.vcf *.vcf.gz *.csv *.tsv *.txt *.xlsx"), ("All files", "*.*")],
            [("CSV files", "*.csv"), ("Excel files", "*.xlsx")],
            ".csv", "_converted",
        )
        if not a.input:
            p.error("no input file chosen (use --input and --output, or pick files in the dialogs)")
    elif not a.output:
        p.error("--output is required when --input is given")

    code = convert(a.input, a.output, a.keep_text)
    if interactive:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass
    sys.exit(code)


if __name__ == "__main__":
    main()
