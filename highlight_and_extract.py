"""
Highlight rows whose gene matches a gene list (e.g. kidney genes),
then extract just those rows into a separate file.

For each target file "X.xlsx" you get, inside "<folder>/Highlighted_Extracted":
    X_highlighted.xlsx -> full file, matching rows in red
    X_extracted.xlsx   -> only the matching (red) rows

Usage:
    py highlight_and_extract.py --folder "C:/path/to/folder" --gene-list "genes.xlsx"
        [--target-col Gene_Name] [--gene-col-hint gene] [--files a.xlsx b.xlsx]
"""

import argparse
import os

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill

import variant_utils as vu

RED_ARGB = "FFFFC7CE"   # highlight and extract always use the same color
red_fill = PatternFill(start_color=RED_ARGB, end_color=RED_ARGB, fill_type="solid")


def load_gene_set(gene_list_path, gene_col_hint):
    if not os.path.exists(gene_list_path):
        raise SystemExit(f"ERROR: gene list file not found -> {gene_list_path}")

    df = pd.read_excel(gene_list_path)
    col = next((c for c in df.columns if gene_col_hint.lower() in str(c).lower()), df.columns[0])
    genes = set(str(g).strip().upper() for g in df[col].dropna().tolist())
    print(f"Loaded {len(genes)} genes from '{os.path.basename(gene_list_path)}' (column used: '{col}')", flush=True)
    return genes


def get_target_files(folder, gene_list_path, files):
    if files:
        return files
    gene_name = os.path.basename(gene_list_path)
    found = [
        f for f in os.listdir(folder)
        if f.lower().endswith(".xlsx")
        and f != gene_name
        and not f.startswith("~$")          # skip Excel temp/lock files
        and "_highlighted" not in f
        and "_extracted" not in f
    ]
    if not found:
        raise SystemExit("ERROR: no target .xlsx files found in the folder.")
    return found


def highlight_and_extract(in_path, gene_set, out_dir, target_col, gene_list_name=""):
    in_name = os.path.basename(in_path)
    print(f"\nProcessing: {in_name}", flush=True)

    if not os.path.exists(in_path):
        print(f"  ERROR: file not found -> {in_path}", flush=True)
        return

    wb = load_workbook(in_path)
    ws = vu.pick_sheet(wb)
    header = [cell.value for cell in ws[1]]

    if target_col not in header:
        print(f"  WARNING: column '{target_col}' not found. Columns present: {header}", flush=True)
        return

    gene_col_idx = header.index(target_col)

    matched_rows = [header]
    matched_count = 0

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        gene_val = str(row[gene_col_idx].value).strip().upper() if row[gene_col_idx].value else ""
        if gene_val in gene_set:
            for cell in row:
                cell.fill = red_fill
            matched_rows.append([cell.value for cell in row])
            matched_count += 1

    base = os.path.splitext(in_name)[0]

    highlighted_path = os.path.join(out_dir, f"{base}_highlighted.xlsx")
    wb.save(highlighted_path)

    extracted_wb = Workbook()
    extracted_ws = extracted_wb.active
    for row_values in matched_rows:
        extracted_ws.append(row_values)
    extracted_path = os.path.join(out_dir, f"{base}_extracted.xlsx")
    extracted_wb.save(extracted_path)

    gene_note = f"Gene list: {gene_list_name}; gene column in the data file: {target_col}."
    vu.cite_output(highlighted_path, "Kidney Genes: highlighted file", notes=[
        f"Input file: {in_name}", gene_note, f"{matched_count} row(s) matched the gene list and are shown in red."])
    vu.cite_output(extracted_path, "Kidney Genes: extracted rows", notes=[
        f"Input file: {in_name}", gene_note, f"Only the {matched_count} matching row(s) are kept."])
    print(f"  Matched {matched_count} rows.", flush=True)
    print(f"  Saved: {highlighted_path}", flush=True)
    print(f"  Saved: {extracted_path}", flush=True)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--folder", default=None, help="folder with the files to scan")
    p.add_argument("--gene-list", required=True, help="gene list file (full path, or name inside the folder)")
    p.add_argument("--target-col", default="Gene_Name")
    p.add_argument("--gene-col-hint", default="gene")
    p.add_argument("--files", nargs="*", default=None, help="specific files to scan (full paths)")
    a = p.parse_args()

    if not a.folder and not a.files:
        raise SystemExit("ERROR: give a folder, or specific files.")

    folder = a.folder or os.path.dirname(os.path.abspath(a.files[0]))
    if not os.path.isdir(folder):
        raise SystemExit(f"ERROR: folder not found -> {folder}")

    gene_list_path = a.gene_list
    if not os.path.isabs(gene_list_path):
        gene_list_path = os.path.join(folder, gene_list_path)

    gene_set = load_gene_set(gene_list_path, a.gene_col_hint)

    if a.files:
        target_paths = [f if os.path.isabs(f) else os.path.join(folder, f) for f in a.files]
    else:
        target_paths = [os.path.join(folder, f) for f in get_target_files(folder, gene_list_path, None)]

    out_dir = os.path.join(folder, "Highlighted_Extracted")
    os.makedirs(out_dir, exist_ok=True)

    for path in target_paths:
        highlight_and_extract(path, gene_set, out_dir, a.target_col, os.path.basename(gene_list_path))

    print("\nDone.", flush=True)


if __name__ == "__main__":
    main()
