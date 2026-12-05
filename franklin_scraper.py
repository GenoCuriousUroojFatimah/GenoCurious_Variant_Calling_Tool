"""
Franklin variant classification (Selenium), no login step.

Works in two modes, chosen automatically:
  1. Franklin only: the file has no "Status" column, so every variant is queried.
  2. After Compare and Classify: the file has a "Status" column, and variants
     with Status "B" are skipped to save time.
Needs the columns #Chrom (or Chrom), Pos, Ref, Alt. The header style does not
matter (#Chrom / Chrom / #CHROM ...).

Error handling:
  Variants that return "Error / Not found" are listed, then rechecked after
  ALL variants have been processed (default 2 recheck rounds, slower wait).
  Variants that still fail are saved separately in "<output>_still_errors.xlsx".

Stop handling:
  When the run is stopped (Stop button, Ctrl+C), a NEW file is created in the
  SAME folder as the input file: "<input name>_stopped_<date>_<time>.xlsx".
  It holds everything done so far (unprocessed rows are blank). Every stop makes
  its own file, so earlier ones are never overwritten.
  A checkpoint ("<input name>_checkpoint.xlsx") is also written every few
  variants, so a hard kill loses very little. It is deleted after a clean
  finish or a clean stop.

Usage:
    py franklin_scraper.py --input "in.xlsx" --output "out_classified.xlsx" [--retries 2]
"""

import argparse
import re
import signal
import sys
import threading
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from selenium import webdriver
from selenium.webdriver.common.by import By

import variant_utils as vu

ERROR_LABEL = "Error / Not found"
CHECKPOINT_EVERY = 20      # save a partial file every N processed variants
FIRST_PASS_WAIT = 5        # seconds to wait for a page on the first pass
RECHECK_WAIT = 8           # seconds to wait for a page when rechecking

stop_event = threading.Event()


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


def setup_stop_handlers():
    for name in ("SIGINT", "SIGTERM", "SIGBREAK"):
        sig = getattr(signal, name, None)
        if sig is not None:
            try:
                signal.signal(sig, _on_signal)
            except (ValueError, OSError):
                pass
    threading.Thread(target=_listen_stdin, daemon=True).start()


# ------------------------------------------------------------ Franklin query
def variant_parts(row, cols):
    """cols maps chrom/pos/ref/alt to the real column names in the file."""
    chrom = vu.normalize_value("chrom", row[cols["chrom"]])
    pos = vu.normalize_value("pos", row[cols["pos"]])
    ref = str(row[cols["ref"]]).strip()
    alt = str(row[cols["alt"]]).strip()
    return chrom, pos, ref, alt


def query_variant(driver, chrom, pos, ref, alt, wait):
    """Return (classification, gene, slider), or None if the run was stopped."""
    url = f"https://franklin.genoox.com/clinical-db/variant/snp/chr{chrom}-{pos}-{ref}-{alt}-hg38"
    try:
        driver.get(url)
        if stop_event.wait(wait):
            return None
        element = driver.find_element(By.CLASS_NAME, "classification-gauge-container")
        full_text = element.text.strip()
        classification = full_text.split("\n")[-1].strip()
        try:
            title_el = driver.find_element(By.CSS_SELECTOR, "[data-qa='variant-title']")
            gene = title_el.text.strip().split(":")[0].strip()
        except Exception:
            gene = ""
        try:
            indicator = driver.find_element(By.CLASS_NAME, "indicator-container")
            style = indicator.get_attribute("style")
            match = re.search(r"left:\s*([-\d.]+)%", style)
            slider = float(match.group(1)) if match else 0.0
        except Exception:
            slider = 0.0
        return classification, gene, slider
    except Exception:
        if stop_event.is_set():
            return None
        return ERROR_LABEL, "", 0.0


# ------------------------------------------------------------ saving
def build_output_df(df, results):
    """Attach results to a copy of the input. Unprocessed rows stay blank."""
    out = df.copy()
    out["Franklin_Classification"] = [r[0] if r else "" for r in results]
    out["Slider_Position"] = [r[2] if r else None for r in results]
    out["Gene_Name"] = [
        r[1] if r and r[0] in ("VUS", "Likely Pathogenic", "Pathogenic") else ""
        for r in results
    ]
    return out


def color_rows(path, classifications, sliders):
    wb = load_workbook(path)
    ws = wb.active

    light_blue = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
    light_orange = PatternFill(start_color="FFD580", end_color="FFD580", fill_type="solid")
    light_red = PatternFill(start_color="FFB3B3", end_color="FFB3B3", fill_type="solid")
    dark_red = PatternFill(start_color="FF6666", end_color="FF6666", fill_type="solid")

    for row_idx, (classification, slider) in enumerate(zip(classifications, sliders), start=2):
        fill = None
        slider = 0.0 if pd.isna(slider) else slider
        if classification == "VUS":
            fill = light_blue if slider < 0 else light_orange
        elif classification == "Likely Pathogenic":
            fill = light_red
        elif classification == "Pathogenic":
            fill = dark_red
        if fill:
            for cell in ws[row_idx]:
                cell.fill = fill
    wb.save(path)


def save_results(df, results, path):
    out = build_output_df(df, results)
    out.to_excel(path, index=False)
    color_rows(path, list(out["Franklin_Classification"]), list(out["Slider_Position"]))
    return out


def safe_save(df, results, path):
    try:
        save_results(df, results, path)
        return True
    except Exception as e:
        print(f"WARNING: could not save '{path}': {e}", flush=True)
        return False


def cite_franklin(path, input_name, has_status):
    notes = [
        f"Input file: {input_name}",
        "Classifications were read from the live Franklin website on the date above and can change over time. "
        "Variants were queried with GRCh38 (hg38) coordinates.",
        f"'{ERROR_LABEL}' means Franklin could not be read for that variant.",
    ]
    if has_status:
        notes.append("Variants with Status B (from Compare and Classify) were not queried and are listed as Benign.")
    vu.cite_output(path, "Franklin Variant Calling", refs=["franklin", "acmg"], notes=notes)


def remove_file(path):
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


# ------------------------------------------------------------ main
def main(excel_input, excel_output, retries):
    setup_stop_handlers()

    input_path = Path(excel_input)
    checkpoint_path = input_path.with_name(input_path.stem + "_checkpoint.xlsx")

    df = pd.read_excel(excel_input, sheet_name=vu.first_data_sheet_name(excel_input))
    n = len(df)
    print(f"Loaded {n} variants", flush=True)

    found, missing = vu.find_columns(list(df.columns), ["chrom", "pos", "ref", "alt"])
    if missing:
        print(f"ERROR: the input file is missing column(s): {[vu.NICE[m] for m in missing]}", flush=True)
        sys.exit(1)
    cols = {name: df.columns[i] for name, i in found.items()}

    has_status = "Status" in df.columns
    if has_status:
        print("Status column found: variants marked B will be skipped.", flush=True)
    else:
        print("No Status column: all variants will be queried on Franklin.", flush=True)

    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")

    # Selenium Manager (built into Selenium 4.6+) detects your installed Chrome
    # version automatically and downloads/caches the matching ChromeDriver.
    driver = webdriver.Chrome(options=options)

    results = [None] * n   # each item: (classification, gene, slider) or None
    processed = 0

    try:
        # Warm up the site once (no login), then go straight to the variants.
        driver.get("https://franklin.genoox.com")
        stop_event.wait(5)
        print("Chrome opened, starting classification...", flush=True)

        # ---------------- first pass: every variant once
        for i, row in df.iterrows():
            if stop_event.is_set():
                break
            status = str(row["Status"]).strip() if has_status else ""
            if status == "B":
                results[i] = ("Benign", "", 0.0)
                print(f"[{i+1}/{n}] Skipping - already Benign", flush=True)
                continue

            chrom, pos, ref, alt = variant_parts(row, cols)
            res = query_variant(driver, chrom, pos, ref, alt, FIRST_PASS_WAIT)
            if res is None:
                break
            results[i] = res
            processed += 1
            print(f"[{i+1}/{n}] chr{chrom}-{pos}-{ref}-{alt} -> {res[0]} | gene: {res[1]} | slider: {res[2]}", flush=True)

            if processed % CHECKPOINT_EVERY == 0:
                safe_save(df, results, checkpoint_path)

        # ---------------- recheck pass: only the errors, after everything else
        if not stop_event.is_set():
            for rnd in range(1, retries + 1):
                err_idx = [i for i, r in enumerate(results) if r and r[0] == ERROR_LABEL]
                if rnd == 1:
                    print(f"\nFirst pass finished. {len(err_idx)} variant(s) returned '{ERROR_LABEL}'.", flush=True)
                if not err_idx:
                    break
                print(f"--- Recheck round {rnd} of {retries}: {len(err_idx)} variant(s) ---", flush=True)
                for k, i in enumerate(err_idx, start=1):
                    if stop_event.is_set():
                        break
                    chrom, pos, ref, alt = variant_parts(df.iloc[i], cols)
                    res = query_variant(driver, chrom, pos, ref, alt, RECHECK_WAIT)
                    if res is None:
                        break
                    results[i] = res
                    print(f"[recheck {k}/{len(err_idx)}] row {i+1} chr{chrom}-{pos}-{ref}-{alt} -> {res[0]} | gene: {res[1]} | slider: {res[2]}", flush=True)
                if stop_event.is_set():
                    break
    finally:
        try:
            driver.quit()
        except Exception:
            pass

    # ---------------- save
    if stop_event.is_set():
        done = sum(1 for r in results if r)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        stopped_path = input_path.with_name(f"{input_path.stem}_stopped_{stamp}.xlsx")
        if safe_save(df, results, stopped_path):
            cite_franklin(stopped_path, input_path.name, has_status)
            print(f"\nStopped. {done} of {n} variants were done.", flush=True)
            print(f"New file created: {stopped_path}", flush=True)
            remove_file(checkpoint_path)
        else:
            print(f"\nStopped. The stop file could not be written; the last checkpoint is {checkpoint_path}", flush=True)
        return

    out = save_results(df, results, excel_output)
    cite_franklin(excel_output, input_path.name, has_status)

    still = out[out["Franklin_Classification"] == ERROR_LABEL]
    if len(still) > 0:
        out_path = Path(excel_output)
        err_path = out_path.with_name(out_path.stem + "_still_errors.xlsx")
        still.to_excel(err_path, index=False)
        cite_franklin(err_path, input_path.name, has_status)
        print(f"\n{len(still)} variant(s) still '{ERROR_LABEL}' after rechecking.", flush=True)
        print(f"Saved separately to {err_path}", flush=True)
    else:
        print("\nNo variants left with errors.", flush=True)

    remove_file(checkpoint_path)

    print(f"Done! File saved to {excel_output}", flush=True)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    p.add_argument("--retries", type=int, default=2,
                   help="how many times to recheck error variants at the end (default 2)")
    a = p.parse_args()
    main(a.input, a.output, a.retries)
