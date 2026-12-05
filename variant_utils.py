"""
variant_utils.py

Shared helpers for the Lab Tools scripts. Keep this file in the same folder
as the scripts (the scripts import it).

What it does
  * Finds the 6 key columns whatever the header style is:
        #Chrom or Chrom (also #CHROM, chr ...), Pos, Ref, Alt, RawScore, PHRED
    Upper/lower case, a leading "#", spaces, "_" and "-" are all ignored,
    and the two files that are compared can use different styles.
  * Normalizes cell values so the same variant written in two files compares
    equal: 5 = 5.0, "chr1" = "1", an Excel number = the same number as CSV text.
    Ref and Alt stay exact (case-sensitive).
  * Reads VCF / CSV / TSV / XLSX files and writes CSV / XLSX files.
  * Opens normal Windows file dialogs when a script is started without
    arguments (double-click or "py script.py").
  * Adds a "Citations" sheet (credit line + references) to generated .xlsx files,
    or a small <name>_citations.txt next to generated .csv files.
"""

import csv
import gzip
import io
import math
import re
from datetime import datetime
from pathlib import Path

# ------------------------------------------------------------------ columns
KEY_NAMES = ["chrom", "pos", "ref", "alt", "rawscore", "phred"]

ALIASES = {
    "chrom": {"chrom", "chr", "chromosome"},
    "pos": {"pos", "position"},
    "ref": {"ref", "reference"},
    "alt": {"alt", "alternate"},
    "rawscore": {"rawscore"},
    "phred": {"phred", "phredscore"},
}

NICE = {
    "chrom": "#Chrom (or Chrom)",
    "pos": "Pos",
    "ref": "Ref",
    "alt": "Alt",
    "rawscore": "RawScore",
    "phred": "PHRED",
}

KEY_DESCRIPTION = "#Chrom/Chrom, Pos, Ref, Alt, RawScore, PHRED"


def canon_header(name):
    """'#Chrom' -> 'chrom', 'Raw_Score' -> 'rawscore'."""
    if name is None:
        return ""
    return re.sub(r"[\s_\-]+", "", str(name).strip().lstrip("#").strip().lower())


def find_columns(headers, names=None):
    """Return ({canonical name: 0-based column index}, [missing canonical names])."""
    names = names or KEY_NAMES
    canon = [canon_header(h) for h in headers]
    found = {}
    for n in names:
        for i, c in enumerate(canon):
            if c in ALIASES[n]:
                found[n] = i
                break
    return found, [n for n in names if n not in found]


def require_columns(headers, names=None, label="The file"):
    """Like find_columns, but raises a readable error if something is missing."""
    found, missing = find_columns(headers, names)
    if missing:
        raise ValueError(
            f"{label} is missing column(s): {', '.join(NICE[m] for m in missing)}. "
            f"Columns found: {[str(h) for h in headers]}"
        )
    return found


# ------------------------------------------------------------------ values
_NUM = re.compile(r"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$")


def _num_str(value):
    """Numbers compare by value ('5', '5.0', 5.0 -> '5'); other text is kept."""
    s = str(value).strip()
    if _NUM.match(s):
        try:
            f = float(s)
        except ValueError:
            return s
        if not math.isfinite(f):
            return s
        if f == int(f) and abs(f) < 1e15:
            return str(int(f))
        return repr(f)
    return s


def normalize_value(name, value):
    """Comparable string for one key cell. name is a canonical column name."""
    if value is None:
        return ""
    if name == "chrom":
        s = _num_str(value)
        if s[:3].lower() == "chr":
            s = s[3:]
        return s
    if name in ("pos", "rawscore", "phred"):
        return _num_str(value)
    return str(value).strip()          # ref / alt: exact, case-sensitive


def row_key(values, idx, names=None):
    """Tuple of normalized key values for one row. idx = canonical name -> column."""
    names = names or KEY_NAMES
    return tuple(
        normalize_value(n, values[idx[n]] if idx[n] < len(values) else None)
        for n in names
    )


# ------------------------------------------------------------------ reading
VCF_DEFAULT_HEADER = ["#CHROM", "POS", "ID", "REF", "ALT", "QUAL", "FILTER", "INFO"]


def _open_text(path):
    path = str(path)
    if path.lower().endswith(".gz"):
        return gzip.open(path, "rt", encoding="utf-8-sig", errors="replace", newline="")
    return open(path, "r", encoding="utf-8-sig", errors="replace", newline="")


def _split_line(line):
    return line.split("\t") if "\t" in line else line.split()


def _fit(headers, rows):
    """Make every row exactly as wide as the header (extra columns get names)."""
    width = max([len(headers)] + [len(r) for r in rows])
    headers = list(headers) + [f"Col{i + 1}" for i in range(len(headers), width)]
    rows = [list(r) + [""] * (width - len(r)) for r in rows]
    return headers, rows


def read_vcf(path):
    """Return (headers, rows). '##' lines are skipped, the '#CHROM' line is the header."""
    headers, rows = None, []
    with _open_text(path) as fh:
        for line in fh:
            line = line.rstrip("\r\n")
            if not line.strip() or line.startswith("##"):
                continue
            if line.startswith("#"):
                if headers is None:
                    headers = _split_line(line)
                continue
            rows.append(_split_line(line))
    if headers is None:
        headers = list(VCF_DEFAULT_HEADER)
    return _fit(headers, rows)


def read_delimited(path):
    """CSV / TSV / TXT (delimiter detected). Lines starting with '##' are skipped."""
    with _open_text(path) as fh:
        lines = [ln for ln in fh.read().splitlines() if ln.strip() and not ln.startswith("##")]
    if not lines:
        return [], []
    first = lines[0]
    delim = max([",", "\t", ";", "|"], key=lambda d: first.count(d))
    if first.count(delim) == 0:
        delim = ","
    table = list(csv.reader(io.StringIO("\n".join(lines)), delimiter=delim))
    headers = [h.strip() for h in table[0]]
    return _fit(headers, table[1:])


def read_xlsx(path):
    from openpyxl import load_workbook

    wb = load_workbook(str(path), data_only=True)
    try:
        ws = pick_sheet(wb)
        table = [["" if v is None else v for v in row] for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    while table and all(str(v).strip() == "" for v in table[-1]):
        table.pop()
    if not table:
        return [], []
    width = max(len(r) for r in table)
    while width > 0 and all(str(r[width - 1] if len(r) >= width else "").strip() == "" for r in table):
        width -= 1
    table = [list(r[:width]) + [""] * (width - len(r[:width])) for r in table]
    headers = [str(h).strip() for h in table[0]]
    return _fit(headers, table[1:])


def read_table(path):
    """Read .xlsx / .vcf / .vcf.gz / .csv / .tsv / .txt into (headers, rows)."""
    low = str(path).lower()
    if low.endswith((".xlsx", ".xlsm")):
        return read_xlsx(path)
    if low.endswith(".xls"):
        raise ValueError("Old .xls files are not supported. Please save the file as .xlsx first.")
    if low.endswith((".vcf", ".vcf.gz")):
        return read_vcf(path)
    return read_delimited(path)


# ------------------------------------------------------------------ writing
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_PLAIN_NUMBER = re.compile(r"^-?(0|[1-9]\d*)(\.\d+)?([eE][-+]?\d+)?$")


def _to_number(s):
    """'123' -> 123, '0.5' -> 0.5. Text like '007' or 'rs12' stays text."""
    if not _PLAIN_NUMBER.match(s):
        return s
    if "." in s or "e" in s.lower():
        try:
            f = float(s)
        except ValueError:
            return s
        return f if math.isfinite(f) else s
    return int(s) if len(s.lstrip("-")) <= 15 else s


def write_csv(path, headers, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(headers)
        w.writerows(rows)
    return len(rows)


def write_xlsx(path, headers, rows, convert_numbers=False, sheet_name="Sheet1"):
    """Write an .xlsx. convert_numbers=True turns number-looking text into real
    numbers (so Excel can sort them), except in the chromosome column."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    if len(rows) > 1048575:
        raise ValueError(
            f"{len(rows)} rows do not fit in one Excel sheet (limit 1,048,575). Use CSV instead."
        )

    text_cols = {i for i, h in enumerate(headers) if canon_header(h) in ALIASES["chrom"]}

    def clean(v, col):
        if v is None:
            return ""
        if isinstance(v, str):
            v = _ILLEGAL.sub("", v)
            if len(v) > 32767:
                v = v[:32767]
            if convert_numbers and col not in text_cols:
                v = _to_number(v)
        return v

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append([_ILLEGAL.sub("", str(h)) for h in headers])
    for cell in ws[1]:
        cell.font = Font(bold=True)

    widths = [len(str(h)) for h in headers]
    formula_cells = []
    for r_i, row in enumerate(rows, start=2):
        vals = [clean(v, c) for c, v in enumerate(row)]
        for c, v in enumerate(vals, start=1):
            if isinstance(v, str) and v.startswith("="):
                formula_cells.append((r_i, c))      # keep as text, not a formula
        ws.append(vals)
        if r_i <= 201:
            for c, v in enumerate(vals):
                if c < len(widths):
                    widths[c] = max(widths[c], len(str(v)))
    for r_i, c in formula_cells:
        ws.cell(row=r_i, column=c).data_type = "s"

    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = min(max(w + 2, 8), 45)
    ws.freeze_panes = "A2"
    wb.save(str(path))
    return len(rows)


def write_table(path, headers, rows, **kwargs):
    """Write .csv or .xlsx depending on the file name."""
    low = str(path).lower()
    if low.endswith(".xlsx"):
        return write_xlsx(path, headers, rows, **kwargs)
    if low.endswith(".csv"):
        return write_csv(path, headers, rows)
    raise ValueError("The output file name must end in .xlsx or .csv")


# ------------------------------------------------------------------ Windows dialogs
def browse_input_output(in_title, in_types, out_types, out_ext, out_tag):
    """Show Windows 'Open' and 'Save as' dialogs. Returns (input, output),
    or (None, None) if cancelled or if no dialog is available."""
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return None, None
    root = tk.Tk()
    root.withdraw()
    try:
        root.attributes("-topmost", True)
    except Exception:
        pass
    try:
        src = filedialog.askopenfilename(title=in_title, filetypes=in_types)
        if not src:
            return None, None
        p = Path(src)
        dst = filedialog.asksaveasfilename(
            title="Save the result as",
            initialdir=str(p.parent),
            initialfile=f"{p.stem}{out_tag}{out_ext}",
            defaultextension=out_ext,
            filetypes=out_types,
        )
        if not dst:
            return None, None
        return str(Path(src)), str(Path(dst))
    finally:
        root.destroy()


# ------------------------------------------------------------------ citations
APP_CREDIT = "GenoCurious Variant Calling Tool by Urooj Fatimah"
CITATION_SHEET = "Citations"

REFERENCES = {
    "cadd17": (
        "Schubach M, Maass T, Nazaretyan L, Röner S, Kircher M. CADD v1.7: using protein language "
        "models, regulatory CNNs and other nucleotide-level scores to improve genome-wide variant "
        "predictions. Nucleic Acids Res. 2024;52(D1):D1143-D1154. doi:10.1093/nar/gkad989"
    ),
    "cadd16": (
        "Rentzsch P, Schubach M, Shendure J, Kircher M. CADD-Splice: improving genome-wide variant "
        "effect prediction using deep learning-derived splice scores. Genome Med. 2021;13:31. "
        "doi:10.1186/s13073-021-00835-9"
    ),
    "cadd2019": (
        "Rentzsch P, Witten D, Cooper GM, Shendure J, Kircher M. CADD: predicting the deleteriousness "
        "of variants throughout the human genome. Nucleic Acids Res. 2019;47(D1):D886-D894. "
        "doi:10.1093/nar/gky1016"
    ),
    "cadd2014": (
        "Kircher M, Witten DM, Jain P, O'Roak BJ, Cooper GM, Shendure J. A general framework for "
        "estimating the relative pathogenicity of human genetic variants. Nat Genet. 2014;46(3):310-315. "
        "doi:10.1038/ng.2892"
    ),
    "franklin": "Franklin by Genoox (RRID:SCR_024547). https://franklin.genoox.com",
    "acmg": (
        "Richards S, Aziz N, Bale S, et al. Standards and guidelines for the interpretation of sequence "
        "variants: a joint consensus recommendation of the American College of Medical Genetics and "
        "Genomics and the Association for Molecular Pathology. Genet Med. 2015;17(5):405-424. "
        "doi:10.1038/gim.2015.30"
    ),
}


def cadd_reference_keys(version=None):
    """References to cite for a CADD version string such as 'GRCh38-v1.7'.
    v1.7 -> all four CADD papers, v1.6 -> three, v1.4/1.5 -> two, older -> the original.
    Unknown version -> all four."""
    m = re.search(r"v1\.(\d+)", str(version or ""))
    if not m:
        return ["cadd17", "cadd16", "cadd2019", "cadd2014"]
    minor = int(m.group(1))
    if minor >= 7:
        return ["cadd17", "cadd16", "cadd2019", "cadd2014"]
    if minor == 6:
        return ["cadd16", "cadd2019", "cadd2014"]
    if minor >= 4:
        return ["cadd2019", "cadd2014"]
    return ["cadd2014"]


def pick_sheet(wb):
    """The first sheet that is not the Citations sheet (falls back to the active one)."""
    for ws in wb.worksheets:
        if ws.title != CITATION_SHEET:
            return ws
    return wb.active


def first_data_sheet_name(path):
    from openpyxl import load_workbook

    wb = load_workbook(str(path), read_only=True)
    try:
        for name in wb.sheetnames:
            if name != CITATION_SHEET:
                return name
        return wb.sheetnames[0]
    finally:
        wb.close()


def _citation_lines(step, refs, notes):
    """Rows of (label, text) shared by the Excel sheet and the .txt file."""
    rows = [
        ("Generated by", APP_CREDIT),
        ("Tool step", step),
        ("Date", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    rows += [("Note", n) for n in notes if n]
    refs = [REFERENCES[k] for k in refs if k in REFERENCES]
    return rows, refs


def add_citation_sheet(path, step, refs=(), notes=()):
    """Add (or refresh) a 'Citations' sheet at the END of an .xlsx file. The data sheet stays
    first and active. Never raises: a failure only prints a warning."""
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Alignment, Font

        rows, ref_texts = _citation_lines(step, refs, notes)
        wb = load_workbook(str(path))
        if CITATION_SHEET in wb.sheetnames:
            del wb[CITATION_SHEET]
        ws = wb.create_sheet(CITATION_SHEET)
        ws.sheet_properties.tabColor = "F06AA8"

        ws.append(["Citations and credits"])
        ws["A1"].font = Font(bold=True, size=14, color="C2185B")
        ws.append([])
        for label, text in rows:
            ws.append([label, text])
            ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
        ws.append([])
        ws.append(["References"])
        ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=12, color="C2185B")
        if ref_texts:
            for i, text in enumerate(ref_texts, start=1):
                ws.append([f"[{i}]", text])
        else:
            ws.append(["", "No external database or published method was used in this step."])
        ws.append([])
        ws.append(["", "Please cite the references above when you publish results based on this file."])
        ws.cell(row=ws.max_row, column=2).font = Font(italic=True)

        ws.column_dimensions["A"].width = 16
        ws.column_dimensions["B"].width = 120
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

        first = wb.worksheets[0]
        for sheet in wb.worksheets:
            sheet.sheet_view.tabSelected = sheet is first
        wb.active = 0
        wb.save(str(path))
        return True
    except Exception as e:
        print(f"WARNING: could not add the Citations sheet to '{path}': {e}", flush=True)
        return False


def write_citation_text(path, step, refs=(), notes=()):
    """Write '<name>_citations.txt' next to a CSV (a CSV cannot hold a second sheet)."""
    try:
        rows, ref_texts = _citation_lines(step, refs, notes)
        out = Path(path)
        txt = out.with_name(out.stem + "_citations.txt")
        lines = ["Citations and credits", "=" * 21, ""]
        lines += [f"{label}: {text}" for label, text in rows]
        lines += ["", "References"]
        lines += [f"[{i}] {t}" for i, t in enumerate(ref_texts, start=1)] or ["No external database or published method was used in this step."]
        lines += ["", "Please cite the references above when you publish results based on this file.", ""]
        txt.write_text("\n".join(lines), encoding="utf-8")
        return True
    except Exception as e:
        print(f"WARNING: could not write the citations file for '{path}': {e}", flush=True)
        return False


def cite_output(path, step, refs=(), notes=(), csv_sidecar=True):
    """Add the credit line and references to a generated file:
    .xlsx -> a 'Citations' sheet; .csv -> a '<name>_citations.txt' file (if csv_sidecar)."""
    low = str(path).lower()
    if low.endswith(".xlsx"):
        return add_citation_sheet(path, step, refs, notes)
    if low.endswith(".csv") and csv_sidecar:
        return write_citation_text(path, step, refs, notes)
    return False
