"""
cadd_api_score.py

Scores SNVs with the CADD web API, so no local CADD install is needed.

Input  (any of): .vcf, .vcf.gz, .csv, .tsv, .txt, .xlsx
       Needs the columns #Chrom (or Chrom), Pos, Ref, Alt. Header style does not
       matter (#Chrom / Chrom / #CHROM ...). If the file already has RawScore /
       PHRED columns they are filled in / updated, otherwise they are added.
Output: .xlsx or .csv (chosen by the output file name). It keeps every input
       column, adds RawScore, PHRED and CADD_API_Status, so it can go straight
       into "Remove Duplicates" and "Compare and Classify".

Rules
  * The API scores single-base SNVs only. Indels / multi-base rows are kept in
    the output with status "Skipped (not a single-base SNV)" and are NOT scored.
  * Rows with several ALT alleles ("A,G") are split into one row per allele.
  * The same variant is only asked once, even if it appears in many rows.
  * Requests that fail (network, server busy) are rechecked at the end
    (default 2 recheck rounds, with a longer wait).
  * If the server does not answer 10 times in a row, the run ends early and
    tells you to try again later (rows not done are marked "Not processed").

Stop handling (same as the Franklin tool)
  When the run is stopped (Stop button, Ctrl+C) a NEW file is created next to the
  input file: "<input name>_stopped_<date>_<time>.xlsx" with everything done so
  far. A checkpoint file ("<input name>_checkpoint.xlsx") is also saved every
  100 variants and removed after a clean finish or a clean stop.

Usage:
    py cadd_api_score.py --input "in.vcf" --output "out.xlsx" [--cadd-version GRCh38-v1.7]
    py cadd_api_score.py          (no arguments: Windows file dialogs open)

Genome build check: for a VCF the header is compared with the CADD version (for example
GRCh38 data with GRCh37-v1.7 stops the run with a message). For every file type the first
40 answers are watched, and the run stops if half or more are "not found", which usually
means the wrong build. Use --no-build-check to switch both checks off.

CADD version: GRCh38-v1.7 for hg38 data, GRCh37-v1.7 for hg19 data. Use the same
version for every sample in a study and write it down with your results.
"""

import argparse
import gzip
import json
import re
import signal
import sys
import threading
import time
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path

import variant_utils as vu

DEFAULT_API = "https://cadd.gs.washington.edu/api/v1.0"
DEFAULT_VERSION = "GRCh38-v1.7"
VERSION_RE = re.compile(r"^(GRCh3[78]-)?v1\.\d+(_inclAnno)?$")

BUILD_PROBE = 40                # check the first N answers for a wrong genome build
BUILD_PROBE_MAX_MISSING = 0.5   # stop if this share of them is "not found"
CHECKPOINT_EVERY = 100          # save a partial file every N variants
MAX_CONSECUTIVE_ERRORS = 10     # server seems down -> end the run early
BASES = set("ACGT")

ST_OK = "Scored"
ST_NOT_FOUND = "Not found in CADD (check genome build and Ref allele)"
ST_SKIPPED = "Skipped (not a single-base SNV)"
ST_BAD = "Skipped (could not read Chrom/Pos/Ref/Alt)"
ST_FAILED = "Request failed (run again)"
ST_PENDING = "Not processed"

stop_event = threading.Event()


# ------------------------------------------------------------ genome build check
CHR1_LENGTH_BUILD = {248956422: "GRCh38", 249250621: "GRCh37"}
_CHR1_RE = re.compile(r"ID=(?:chr)?1,.*?length=(\d+)")
_B38_RE = re.compile(r"GRCh38|hg38|assembly38", re.IGNORECASE)
_B37_RE = re.compile(r"GRCh37|hg19|b37|hs37d5|human_g1k_v37", re.IGNORECASE)


def version_build(version):
    """'GRCh38-v1.7' -> 'GRCh38'. None when the version has no build prefix."""
    m = re.match(r"^(GRCh3[78])-", version)
    return m.group(1) if m else None


def detect_vcf_build(path):
    """Read only the header of a VCF and return 'GRCh38', 'GRCh37' or None.
    Order: the GenoCurious VCFprep '##genomeBuild' line, the chr1 contig length,
    then build words in the header (hg38, GRCh37, hg19, b37 ...)."""
    opener = gzip.open if str(path).lower().endswith(".gz") else open
    contig_build, text_hits = None, set()
    try:
        with opener(path, "rt", encoding="utf-8", errors="replace") as fh:
            for line in fh:
                if not line.startswith("#"):
                    break
                if line.startswith("##genomeBuild="):
                    value = line.split("=", 1)[1].strip()
                    return "GRCh38" if _B38_RE.search(value) else "GRCh37" if _B37_RE.search(value) else None
                m = _CHR1_RE.search(line)
                if m and contig_build is None:
                    contig_build = CHR1_LENGTH_BUILD.get(int(m.group(1)))
                if _B38_RE.search(line):
                    text_hits.add("GRCh38")
                if _B37_RE.search(line):
                    text_hits.add("GRCh37")
    except OSError:
        return None
    if contig_build:
        return contig_build
    return next(iter(text_hits)) if len(text_hits) == 1 else None


# ------------------------------------------------------------ stop handling
def _listen_stdin():
    """The app writes 'STOP' to stdin when the Stop button is pressed."""
    try:
        for line in sys.stdin:
            if line.strip().upper() == "STOP":
                stop_event.set()
                return
    except Exception:
        pass


def _on_signal(signum, frame):
    stop_event.set()


def setup_stop_handlers(listen_stdin):
    for name in ("SIGINT", "SIGTERM", "SIGBREAK"):
        sig = getattr(signal, name, None)
        if sig is not None:
            try:
                signal.signal(sig, _on_signal)
            except (ValueError, OSError):
                pass
    if listen_stdin:
        threading.Thread(target=_listen_stdin, daemon=True).start()


# ------------------------------------------------------------ CADD API
def _num(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return value


def parse_response(body, key):
    """Return (status, RawScore, PHRED, message) from the API's JSON reply."""
    try:
        data = json.loads(body)
    except ValueError:
        return ST_FAILED, "", "", "reply was not valid JSON"
    items = data if isinstance(data, list) else [data]
    items = [{str(k).lower(): v for k, v in d.items()} for d in items if isinstance(d, dict)]
    if not items:
        return ST_NOT_FOUND, "", "", ""
    pick = next(
        (d for d in items
         if str(d.get("ref", "")).upper() == key[2] and str(d.get("alt", "")).upper() == key[3]),
        items[0],
    )
    raw, phred = pick.get("rawscore"), pick.get("phred")
    if raw in (None, "") and phred in (None, ""):
        return ST_NOT_FOUND, "", "", ""
    return ST_OK, _num(raw), _num(phred), ""


def fetch_score(api_base, version, key, timeout):
    """One API request. key = (chrom, pos, ref, alt). Returns (status, raw, phred, message)."""
    chrom, pos, ref, alt = key
    url = f"{api_base}/{version}/{chrom}:{pos}_{ref}_{alt}"
    req = urllib.request.Request(
        url, headers={"User-Agent": "LabTools-CADD/1.0", "Accept": "application/json"}
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return ST_NOT_FOUND, "", "", ""
        return ST_FAILED, "", "", f"HTTP {e.code}"
    except Exception as e:                      # no internet, timeout, SSL ...
        reason = getattr(e, "reason", None) or e
        return ST_FAILED, "", "", str(reason)[:120]
    return parse_response(body, key)


# ------------------------------------------------------------ rows -> keys
def expand_multiallelic(rows, alt_i):
    """One row per ALT allele when ALT is 'A,G'. Returns (new_rows, rows_added)."""
    out, added = [], 0
    for r in rows:
        alt = str(r[alt_i]).strip()
        if "," in alt:
            parts = [a.strip() for a in alt.split(",") if a.strip()]
            for a in parts:
                nr = list(r)
                nr[alt_i] = a
                out.append(nr)
            added += max(len(parts) - 1, 0)
        else:
            out.append(list(r))
    return out, added


def make_key(row, idx):
    """(chrom, pos, ref, alt) for the API, or a status string if the row can't be scored."""
    chrom = vu.normalize_value("chrom", row[idx["chrom"]])
    pos = vu.normalize_value("pos", row[idx["pos"]])
    ref = vu.normalize_value("ref", row[idx["ref"]]).upper()
    alt = vu.normalize_value("alt", row[idx["alt"]]).upper()
    if not chrom or not pos.isdigit() or not ref or not alt:
        return ST_BAD
    if len(ref) != 1 or len(alt) != 1 or ref not in BASES or alt not in BASES:
        return ST_SKIPPED
    if not chrom.isdigit():
        chrom = chrom.upper()
    return (chrom, pos, ref, alt)


# ------------------------------------------------------------ output
def build_output(headers, rows, idx, row_keys, results):
    """Return (out_headers, out_rows, status_counts)."""
    out_headers = list(headers)
    raw_i, phred_i = idx.get("rawscore"), idx.get("phred")
    if raw_i is None:
        out_headers.append("RawScore")
        raw_i = len(out_headers) - 1
    if phred_i is None:
        out_headers.append("PHRED")
        phred_i = len(out_headers) - 1
    if "CADD_API_Status" in out_headers:
        status_i = out_headers.index("CADD_API_Status")
    else:
        out_headers.append("CADD_API_Status")
        status_i = len(out_headers) - 1
    n = len(out_headers)

    out_rows, counts = [], {}
    for row, k in zip(rows, row_keys):
        r = list(row) + [""] * (n - len(row))
        if isinstance(k, str):
            status = k
        else:
            res = results.get(k)
            if res is None:
                status = ST_PENDING
            else:
                status = res[0]
                if status == ST_OK:
                    r[raw_i], r[phred_i] = res[1], res[2]
        r[status_i] = status
        counts[status] = counts.get(status, 0) + 1
        out_rows.append(r)
    return out_headers, out_rows, counts


def safe_save(path, headers, rows, idx, row_keys, results):
    try:
        out_headers, out_rows, counts = build_output(headers, rows, idx, row_keys, results)
        vu.write_table(path, out_headers, out_rows, convert_numbers=True)
        return counts
    except Exception as e:
        print(f"WARNING: could not save '{path}': {e}", flush=True)
        return None


def cite_cadd(path, input_name, args, api_base, counts=None):
    notes = [
        f"Input file: {input_name}",
        f"Scored with CADD {args.cadd_version} through the CADD web API ({api_base}).",
        "The API scores single-base SNVs only; indels are marked Skipped and have no new score here.",
        "PHRED is the scaled score (10 = top 10% most deleterious, 20 = top 1%, 30 = top 0.1%). "
        "CADD prioritizes variants and is not a diagnosis by itself.",
        "Check the CADD license terms at https://cadd.gs.washington.edu if your use is commercial.",
    ]
    if counts:
        notes.append("Rows: " + "; ".join(f"{c} {s}" for s, c in sorted(counts.items(), key=lambda kv: -kv[1])))
    vu.cite_output(path, "CADD API Scoring", refs=vu.cadd_reference_keys(args.cadd_version), notes=notes)


def remove_file(path):
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


def log_result(prefix, key, res):
    chrom, pos, ref, alt = key
    status, raw, phred, msg = res
    if status == ST_OK:
        tail = f"PHRED {phred} | raw {raw}"
    elif msg:
        tail = f"{status}: {msg}"
    else:
        tail = status
    print(f"{prefix} chr{chrom}-{pos}-{ref}-{alt} -> {tail}", flush=True)


# ------------------------------------------------------------ main
def run(args, interactive):
    setup_stop_handlers(listen_stdin=not interactive)

    input_path, output_path = Path(args.input), Path(args.output)
    if not input_path.is_file():
        print(f"ERROR: input file not found: {input_path}", flush=True)
        return 1
    if output_path.suffix.lower() not in (".xlsx", ".csv"):
        print("ERROR: the output file name must end in .xlsx or .csv", flush=True)
        return 1
    if output_path.resolve() == input_path.resolve():
        print("ERROR: the output file must be different from the input file.", flush=True)
        return 1
    if not VERSION_RE.match(args.cadd_version):
        print(f"ERROR: unknown CADD version '{args.cadd_version}'. Examples: GRCh38-v1.7, GRCh37-v1.7", flush=True)
        return 1
    api_base = args.api_base.rstrip("/")

    # ---------------- genome build check (the VCF header against the CADD version)
    want_build = version_build(args.cadd_version)
    if args.build_check:
        if input_path.name.lower().endswith((".vcf", ".vcf.gz")):
            file_build = detect_vcf_build(input_path)
            if file_build and want_build and file_build != want_build:
                print(f"ERROR: genome build mismatch. The VCF says {file_build}, but CADD version "
                      f"{args.cadd_version} is for {want_build}.", flush=True)
                print("Scores from the wrong build would be wrong without any error message, so the run was stopped.", flush=True)
                print(f"Choose a CADD version for {file_build}, for example {file_build}-v1.7, and run again.", flush=True)
                return 1
            if file_build:
                print(f"Genome build check: the VCF says {file_build} and CADD version {args.cadd_version} matches.", flush=True)
            else:
                print(f"WARNING: the VCF header does not say which genome build it uses. Make sure it is "
                      f"{want_build or 'the build of your CADD version'}.", flush=True)
        else:
            print(f"Note: a {input_path.suffix} file does not carry the genome build. Make sure the data is "
                  f"{want_build or 'the build of your CADD version'}. The run also checks the first answers "
                  "and stops if most variants are not found, which usually means the wrong build.", flush=True)

    try:
        headers, rows = vu.read_table(input_path)
        idx = vu.require_columns(headers, ["chrom", "pos", "ref", "alt"], label="The input file")
    except Exception as e:
        print(f"ERROR: {e}", flush=True)
        return 1
    if not rows:
        print("ERROR: the input file has no variant rows.", flush=True)
        return 1
    optional, _ = vu.find_columns(headers, ["rawscore", "phred"])
    idx = {**idx, **optional}

    print(f"Loaded {len(rows)} rows from '{input_path.name}'", flush=True)
    print("Columns used: " + ", ".join(f"{vu.NICE[k]} = '{headers[i]}'" for k, i in idx.items() if k in ("chrom", "pos", "ref", "alt")), flush=True)

    rows, added = expand_multiallelic(rows, idx["alt"])
    if added:
        print(f"{added} extra row(s) created by splitting multi-allelic ALT values (A,G -> A and G).", flush=True)

    row_keys = [make_key(r, idx) for r in rows]
    unique = list(dict.fromkeys(k for k in row_keys if isinstance(k, tuple)))
    skipped = sum(1 for k in row_keys if isinstance(k, str))
    print(f"{len(unique)} unique SNV(s) to score, {skipped} row(s) skipped (indels / unreadable).", flush=True)
    print(f"CADD version: {args.cadd_version}  |  server: {api_base}", flush=True)
    if unique:
        est = int(len(unique) * (args.delay + 0.4))
        print(f"Estimated time: about {est // 60} min {est % 60} s", flush=True)

    checkpoint_path = input_path.with_name(input_path.stem + "_checkpoint.xlsx")
    results = {}
    unreachable = False
    consecutive = 0
    probe_done = not args.build_check
    probe_n = probe_missing = 0
    build_suspect = False

    # ---------------- first pass: every unique variant once
    for n, key in enumerate(unique, start=1):
        if stop_event.is_set():
            break
        res = fetch_score(api_base, args.cadd_version, key, args.timeout)
        results[key] = res[:3]
        log_result(f"[{n}/{len(unique)}]", key, res)
        if not probe_done and res[0] in (ST_OK, ST_NOT_FOUND):
            probe_n += 1
            probe_missing += res[0] == ST_NOT_FOUND
            if probe_n >= BUILD_PROBE:
                probe_done = True
                if probe_missing / probe_n >= BUILD_PROBE_MAX_MISSING:
                    build_suspect = True
                    print(f"\nSTOPPED: {probe_missing} of the first {probe_n} variants were not found in CADD. "
                          "This almost always means that the file and the CADD version use different genome "
                          f"builds (for example hg38 data with GRCh37-v1.7, you chose {args.cadd_version}), "
                          "or that the Ref alleles do not match the reference.", flush=True)
                    break
        if res[0] == ST_FAILED:
            consecutive += 1
            if "429" in res[3] and stop_event.wait(10):
                break
            if consecutive >= MAX_CONSECUTIVE_ERRORS:
                unreachable = True
                print(f"\nThe CADD server did not answer {MAX_CONSECUTIVE_ERRORS} times in a row. "
                      "Ending early. Check your internet connection or try again later.", flush=True)
                break
        else:
            consecutive = 0
        if n % CHECKPOINT_EVERY == 0:
            safe_save(checkpoint_path, headers, rows, idx, row_keys, results)
        if stop_event.wait(args.delay):
            break

    if build_suspect:
        print("No output file was written. Check the genome build and the CADD version, then run again. "
              "To skip this safety check, add --no-build-check.", flush=True)
        return 1

    # ---------------- recheck pass: only the failed requests, after everything else
    if not stop_event.is_set() and not unreachable:
        for rnd in range(1, args.retries + 1):
            failed = [k for k in unique if results.get(k, (None,))[0] == ST_FAILED]
            if rnd == 1:
                print(f"\nFirst pass finished. {len(failed)} request(s) failed.", flush=True)
            if not failed:
                break
            print(f"--- Recheck round {rnd} of {args.retries}: {len(failed)} variant(s) ---", flush=True)
            if stop_event.wait(5 * rnd):
                break
            for k, key in enumerate(failed, start=1):
                if stop_event.is_set():
                    break
                res = fetch_score(api_base, args.cadd_version, key, args.timeout * 2)
                results[key] = res[:3]
                log_result(f"[recheck {k}/{len(failed)}]", key, res)
                if stop_event.wait(args.delay * 2):
                    break
            if stop_event.is_set():
                break

    # ---------------- save
    if stop_event.is_set():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        stopped_path = input_path.with_name(f"{input_path.stem}_stopped_{stamp}.xlsx")
        done = sum(1 for r in results.values() if r[0] in (ST_OK, ST_NOT_FOUND))
        stopped_counts = safe_save(stopped_path, headers, rows, idx, row_keys, results)
        if stopped_counts is not None:
            cite_cadd(stopped_path, input_path.name, args, api_base, stopped_counts)
            print(f"\nStopped. {done} of {len(unique)} variants were done.", flush=True)
            print(f"New file created: {stopped_path}", flush=True)
            remove_file(checkpoint_path)
        else:
            print(f"\nStopped. The stop file could not be written; the last checkpoint is {checkpoint_path}", flush=True)
        return 0

    counts = safe_save(output_path, headers, rows, idx, row_keys, results)
    if counts is None:
        print(f"ERROR: could not write the output file. The last checkpoint is {checkpoint_path}", flush=True)
        return 1
    remove_file(checkpoint_path)
    cite_cadd(output_path, input_path.name, args, api_base, counts)

    print("\nSummary (rows):", flush=True)
    for status, c in sorted(counts.items(), key=lambda kv: -kv[1]):
        print(f"  {c:>7}  {status}", flush=True)
    incomplete = counts.get(ST_FAILED, 0) + counts.get(ST_PENDING, 0)
    if incomplete:
        print(f"\nFinished, but {incomplete} row(s) could not be scored (see the CADD_API_Status column).", flush=True)
        print(f"File saved to {output_path}", flush=True)
        print("Run the tool again later to score them.", flush=True)
    else:
        print(f"\nDone! File saved to {output_path}", flush=True)
    not_found_unique = sum(1 for k in unique if results.get(k, (None,))[0] == ST_NOT_FOUND)
    if args.build_check and len(unique) >= 5 and not_found_unique / len(unique) >= 0.5:
        print(f"WARNING: {not_found_unique} of {len(unique)} variants were not found in CADD. This usually means "
              f"the wrong genome build (you chose {args.cadd_version}) or Ref alleles that do not match the reference.", flush=True)
    print(f"Record with your results: CADD {args.cadd_version}, run on {datetime.now():%Y-%m-%d}.", flush=True)

    scored = counts.get(ST_OK, 0)
    if scored == 0 and (counts.get(ST_FAILED, 0) or counts.get(ST_PENDING, 0)):
        return 1
    return 0


def main():
    p = argparse.ArgumentParser(description="Score SNVs with the CADD API.")
    p.add_argument("--input", default=None, help=".vcf / .csv / .tsv / .xlsx with #Chrom, Pos, Ref, Alt")
    p.add_argument("--output", default=None, help=".xlsx or .csv file to create")
    p.add_argument("--cadd-version", default=DEFAULT_VERSION,
                   help="e.g. GRCh38-v1.7 (hg38) or GRCh37-v1.7 (hg19). Default GRCh38-v1.7")
    p.add_argument("--retries", type=int, default=2,
                   help="how many times to recheck failed requests at the end (default 2)")
    p.add_argument("--delay", type=float, default=0.3,
                   help="seconds to wait between requests, be polite to the server (default 0.3)")
    p.add_argument("--timeout", type=int, default=60, help="seconds to wait for one answer (default 60)")
    p.add_argument("--no-build-check", dest="build_check", action="store_false",
                   help="do not compare the genome build of the VCF with the CADD version, and do not stop "
                        "when most variants are not found")
    p.add_argument("--api-base", default=DEFAULT_API, help=argparse.SUPPRESS)
    a = p.parse_args()

    interactive = not a.input
    if interactive:
        a.input, a.output = vu.browse_input_output(
            "Choose the variant file to score with CADD",
            [("Variant files", "*.vcf *.vcf.gz *.csv *.tsv *.txt *.xlsx"), ("All files", "*.*")],
            [("Excel files", "*.xlsx"), ("CSV files", "*.csv")],
            ".xlsx", "_cadd_scored",
        )
        if not a.input:
            p.error("no input file chosen (use --input and --output, or pick files in the dialogs)")
    elif not a.output:
        p.error("--output is required when --input is given")

    code = run(a, interactive)
    if interactive:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass
    sys.exit(code)


if __name__ == "__main__":
    main()
