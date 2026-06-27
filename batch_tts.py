"""
Batch Sarvam TTS Workflow
==========================
Scans TTS/ for all *.xlsx files (any filename), processes each one in sorted
order. Each sheet must follow this layout (rows 3-26):

  Column E — English file names
  Column F — Kannada file names
  Column G — English script/content
  Column H — Kannada script/content

Output WAV files are named after the file names in columns E and F, written to:
  output/<excel_filename>/<file_name_from_E_or_F>.wav

The output subfolder is named after the Excel file (without extension), so:
  TTS/MySpeech.xlsx  →  output/MySpeech/
  TTS/batch_01.xlsx  →  output/batch_01/

After every file:
  - Any failed cells are retried once automatically (handled inside tts_workflow).
  - Results are collected and a full batch report is printed at the end.

Folder setup (one-time, manual):
  1. Create a TTS/ folder next to this script.
  2. Drop any *.xlsx files inside — names don't matter.
  3. Run: python batch_tts.py
  The output/ folder and per-file subfolders are created automatically.

Usage:
  python batch_tts.py                          # TTS/ and output/ in current dir
  python batch_tts.py <tts_folder>             # custom TTS folder
  python batch_tts.py <tts_folder> <out_root>  # custom both
"""

import os
import sys
import glob

from tts_workflow import run_workflow


def main():
    tts_folder  = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.getcwd(), "TTS")
    output_root = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.getcwd(), "output")

    if not os.path.isdir(tts_folder):
        print(f"Error: TTS folder not found — {tts_folder}")
        print("Create a 'TTS' folder next to this script and place your Excel files inside.")
        sys.exit(1)

    xlsx_files = sorted(glob.glob(os.path.join(tts_folder, "*.xlsx")))
    if not xlsx_files:
        print(f"No .xlsx files found in {tts_folder}")
        sys.exit(0)

    print(f"\nBatch TTS Processor")
    print(f"===================")
    print(f"TTS folder   : {tts_folder}")
    print(f"Output root  : {output_root}")
    print(f"Files found  : {len(xlsx_files)}\n")

    # Accumulate across all files: {stem: (ok_list, fail_list)}
    batch_report: dict[str, tuple[list, list]] = {}

    for i, xlsx_path in enumerate(xlsx_files, 1):
        stem = os.path.splitext(os.path.basename(xlsx_path))[0]
        output_dir = os.path.join(output_root, stem)

        print(f"\n{'#' * 55}")
        print(f"# File {i}/{len(xlsx_files)}: {stem}")
        print(f"{'#' * 55}")

        try:
            ok, failed = run_workflow(excel_path=xlsx_path, output_dir=output_dir)
        except Exception as exc:
            print(f"\n[BATCH ERROR] Could not process {stem}: {exc}")
            ok, failed = [], [("(entire file)", str(exc))]

        batch_report[stem] = (ok, failed)

    # ── Final batch report ──────────────────────────────────────────────────
    print(f"\n{'=' * 55}")
    print(f"BATCH REPORT — ALL FILES")
    print(f"{'=' * 55}\n")

    total_ok   = 0
    total_fail = 0

    for stem, (ok, failed) in batch_report.items():
        total_ok   += len(ok)
        total_fail += len(failed)
        status = "ALL OK" if not failed else f"{len(failed)} FAILED"
        print(f"  {stem}")
        print(f"    Converted : {len(ok)}   |   Failed : {len(failed)}   [{status}]")
        for label, err in failed:
            wav_label = label.replace(".mp3", ".wav")
            print(f"    [FAIL] {wav_label}")
            print(f"           {err}")
        print()

    print(f"{'─' * 55}")
    print(f"Total converted : {total_ok}")
    print(f"Total failed    : {total_fail}")
    print(f"Output root     : {output_root}")
    if total_fail == 0:
        print("\nAll files processed successfully.")
    else:
        print(f"\n{total_fail} cell(s) could not be converted even after retry — see above.")


if __name__ == "__main__":
    main()
