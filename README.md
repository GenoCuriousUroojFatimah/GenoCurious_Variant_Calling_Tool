# GenoCurious Variant Calling Tool by Urooj Fatimah uroojfatimah74@gmail.com

A desktop app that bundles lab scripts for variant file handling, CADD scoring and Franklin classification. Built with PySide6. Pink theme with a DNA helix and test tubes, in dark and light mode (Options button above the tool list > Switch dark / light).

## Tools
1. Remove Duplicates: matches on #Chrom (or Chrom), Pos, Ref, Alt, RawScore, PHRED
2. Compare and Classify: matches against a standard bank file on the same 6 columns and adds a Status column (B, LB, VUS, LP, P)
3. Franklin Variant Calling: classifies variants on Franklin with no login. Works on its own, or after tool 2 (B variants are then skipped)
4. Kidney Genes: highlights and extracts rows whose gene is in a gene list
5. Extract Error Rows
6. Remove Error Rows
7. CADD API Scoring: scores SNVs through the CADD web API (VCF, CSV or Excel in; Excel or CSV out)
8. VCF to CSV
9. CSV to Excel

## Citations in generated files
Every file the tools generate carries a credit line and the references for what was used:
- Excel (.xlsx) outputs get a pink **Citations** sheet at the end. The data stays on the first sheet, and all tools ignore the Citations sheet when they read a file.
- CSV outputs from the CADD tool get a `<name>_citations.txt` file next to them (a CSV cannot hold a second sheet). The format converters add a Citations sheet to .xlsx results only.
- The sheet lists the tool step, run date, notes (input file, CADD version used, standard bank name ...) and references: CADD (v1.7, CADD-Splice, 2019 and 2014 papers, chosen by the CADD version used), Franklin by Genoox (RRID:SCR_024547) and the ACMG/AMP 2015 guideline for B, LB, VUS, LP and P.
- Please cite those references when you publish results. Check CADD's license terms at https://cadd.gs.washington.edu if your use is commercial.

## Column names
Tools 1, 2, 3 and 7 find the key columns by name, so the header can be written
`#Chrom` or `Chrom` (also `#CHROM`, any capitalization), and the two files in tool 2
do not have to use the same style. Numbers compare by value (5 = 5.0) and `chr1` = `1`.
Ref and Alt are case-sensitive.

## Requirements
- Windows with Python (the `py` command)
- `py -m pip install -r requirements.txt`
- Google Chrome (tool 3)
- Internet connection (tools 3 and 7). Tool 7 needs no extra packages.

## Run
    py app.py

## Build a double-click exe
Run `build_exe.bat`, then open `dist\GenoCurious\GenoCurious.exe`.

## Standard bank file
Not included. Tool 2 needs your own bank .xlsx with the columns #Chrom, Pos, Ref, Alt, RawScore, PHRED and Franklin_Classification. Results depend on the bank used, so record which version was used.

## CADD API (tool 7)
- Choose the CADD version to match your data: `GRCh38-v1.7` for hg38, `GRCh37-v1.7` for hg19. Use the same version for a whole study and record it with the results.
- **Genome build check:** for a VCF, the header (the chr1 contig length, a `##genomeBuild` line from the VCFprep tool, or words such as hg38 / GRCh37) is compared with the CADD version. If they disagree, for example GRCh38 data with `GRCh37-v1.7`, the run stops with a message before any request. For every file type, the first 40 answers are watched, and the run stops without writing a file if half or more are "not found", which usually means the wrong build. A CSV or Excel file does not carry its build, so check it yourself. Add `--no-build-check` on the command line to switch both checks off.
- Input needs #Chrom (or Chrom), Pos, Ref, Alt. If RawScore / PHRED columns exist they are updated, otherwise they are added, together with a `CADD_API_Status` column.
- The API scores single-base SNVs only. Indels are kept in the output marked "Skipped" and are not scored.
- Rows with several ALT alleles (A,G) are split into one row per allele. Repeated variants are queried once.
- Failed requests are rechecked at the end. If the server does not answer 10 times in a row the run ends early; run it again later.
- The API is experimental and meant for modest numbers of variants. For very large files use the CADD pre-scored files or a local install.
- Use PHRED for interpretation. CADD helps prioritize variants and is only one line of evidence.
- Stop creates `<input>_stopped_<date>_<time>.xlsx` next to the input file, like tool 3.

## Converters (tools 8 and 9)
Both use `convert_format.py`, which picks the conversion from the file names. VCF to CSV keeps all columns and removes the `##` lines. CSV to Excel turns number-looking text into numbers (the chromosome column stays text). Run on its own without arguments, it opens normal Windows file dialogs.

## Franklin
Classifications are read from the live Franklin website, so they can change between runs. Record the run date with outputs. Check Franklin's terms of use before running large batches.

## Reference Database
If you would like to incorporate a workflow that compares called variants against a reference database and performs further variant classification on the remaining variants, you can contact me at uroojfatimah74@gmail.com to request access to the database. Similarly, if you need a reference list of renal (kidney disease-associated) genes for gene-based variant filtering and comparison, you can request the gene list through the same email address.

## How to Delete History?
Close the app.
Open your user folder in File Explorer. The file is hidden because its name starts with a dot, so choose View, then Show, then Hidden items.
Delete .lab_tools_history.jsonl. The app creates a new one at the next run, and the History page starts empty.

## Data
Do not commit patient or variant files to this repository.

## Add a tool
Copy the script into `scripts/` and add an entry to `tools.json`. No change to `app.py` is needed.
Keep `scripts/variant_utils.py` in the same folder: tools 1, 2, 3, 7, 8 and 9 import it.
