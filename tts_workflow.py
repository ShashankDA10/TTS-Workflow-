"""
Sarvam TTS Workflow
====================
Reads an Excel sheet with:
  - Column E (rows 3-26): English file names
  - Column F (rows 3-26): Kannada file names
  - Column G (rows 3-26): English script/content
  - Column H (rows 3-26): Kannada script/content

Output WAV files named after the file names in columns E and F.

Usage:
  python tts_workflow.py <path_to_excel.xlsx>

Requires:
  SARVAM_API_KEY in .env or environment.
"""

import os
import sys
import re
import time
import base64
import requests
import openpyxl
from dotenv import load_dotenv

load_dotenv()


SARVAM_TTS_URL = "https://api.sarvam.ai/text-to-speech"

LANGUAGE_CONFIG = {
    "english": {
        "code": "en-IN",
        "speaker": "pooja",
    },
    "kannada": {
        "code": "kn-IN",
        "speaker": "pooja",
    },
}

START_ROW = 3
END_ROW = 26
MAX_RETRIES = 3
RETRY_DELAY = 3


def get_api_key() -> str:
    key = os.environ.get("SARVAM_API_KEY", "").strip()
    if not key:
        raise EnvironmentError(
            "SARVAM_API_KEY environment variable is not set.\n"
            "  Windows : set SARVAM_API_KEY=your_key_here\n"
            "  Linux/macOS: export SARVAM_API_KEY=your_key_here"
        )
    return key


def safe_filename(text: str) -> str:
    """Strip characters not safe for filenames."""
    return re.sub(r'[\\/:*?"<>|]', "", str(text).strip()).strip()


def read_excel(path: str) -> list[dict]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = []

    for row in ws.iter_rows(min_row=START_ROW, max_row=END_ROW, values_only=True):
        eng_name = row[4] if len(row) > 4 else None  # Column E — English file name
        kan_name = row[5] if len(row) > 5 else None  # Column F — Kannada file name
        eng_text = row[6] if len(row) > 6 else None  # Column G — English script
        kan_text = row[7] if len(row) > 7 else None  # Column H — Kannada script

        rows.append({
            "english_filename": str(eng_name).strip() if eng_name is not None else "",
            "kannada_filename": str(kan_name).strip() if kan_name is not None else "",
            "english":          str(eng_text).strip() if eng_text is not None else "",
            "kannada":          str(kan_text).strip() if kan_text is not None else "",
        })

    wb.close()
    return rows


def call_sarvam_tts(text: str, language_code: str, speaker: str, api_key: str) -> bytes:
    payload = {
        "text": text,
        "target_language_code": language_code,
        "speaker": speaker,
        "model": "bulbul:v3",
        "speech_sample_rate": 22050,
        "enable_preprocessing": True,
    }
    headers = {
        "api-subscription-key": api_key,
        "Content-Type": "application/json",
    }

    for attempt in range(1, MAX_RETRIES + 1):
        resp = requests.post(SARVAM_TTS_URL, json=payload, headers=headers, timeout=30)

        if resp.status_code == 200:
            # Sarvam returns JSON: {"audios": ["<base64_wav>"]}
            try:
                data = resp.json()
            except Exception:
                raise RuntimeError(
                    f"Sarvam returned 200 but response is not valid JSON.\n"
                    f"Raw response (first 200 chars): {resp.text[:200]}"
                )

            audios = data.get("audios")
            if not audios or not isinstance(audios, list) or not audios[0]:
                raise RuntimeError(
                    f"Sarvam response missing 'audios' field.\nFull response: {data}"
                )

            try:
                audio_bytes = base64.b64decode(audios[0])
            except Exception as e:
                raise RuntimeError(f"Failed to base64-decode audio from Sarvam: {e}")

            # Validate it's a WAV file (starts with RIFF header)
            if not audio_bytes.startswith(b"RIFF"):
                raise RuntimeError(
                    f"Decoded audio does not look like a valid WAV file. "
                    f"First 16 bytes: {audio_bytes[:16]}"
                )

            return audio_bytes

        if resp.status_code == 429:
            wait = RETRY_DELAY * attempt
            print(f"    Rate limited — waiting {wait}s (attempt {attempt}/{MAX_RETRIES})")
            time.sleep(wait)
            continue

        if resp.status_code == 401:
            raise RuntimeError("API key is invalid or unauthorized (HTTP 401). Check your SARVAM_API_KEY.")

        if resp.status_code == 422:
            try:
                err = resp.json()
            except Exception:
                err = resp.text
            raise RuntimeError(f"Invalid request (HTTP 422) — check text/language/speaker values:\n{err}")

        try:
            err = resp.json()
        except Exception:
            err = resp.text
        raise RuntimeError(
            f"Sarvam API error {resp.status_code} for text {repr(text[:60])}:\n{err}"
        )

    raise RuntimeError(f"Sarvam API failed after {MAX_RETRIES} retries.")


def save_audio(audio_bytes: bytes, output_dir: str, filename: str) -> str:
    os.makedirs(output_dir, exist_ok=True)
    wav_filename = filename.replace(".mp3", ".wav")
    path = os.path.join(output_dir, wav_filename)
    with open(path, "wb") as f:
        f.write(audio_bytes)
    return path


def _try_one_cell(text: str, lang: str, cfg: dict, filename: str, output_dir: str, api_key: str) -> tuple:
    """Attempt TTS for a single cell. Returns (filename, saved_path, bytes) on success, raises on failure."""
    preview = text[:70] + ("..." if len(text) > 70 else "")
    print(f"\n  [{lang.upper()}] {filename}")
    print(f"    Text   : {preview}")
    print(f"    Calling Sarvam TTS API...", end=" ", flush=True)

    audio_bytes = call_sarvam_tts(
        text=text,
        language_code=cfg["code"],
        speaker=cfg["speaker"],
        api_key=api_key,
    )
    print(f"OK  ({len(audio_bytes):,} bytes received)")
    saved_path = save_audio(audio_bytes, output_dir, filename)
    print(f"    Saved  : {saved_path}")
    return (filename, saved_path, len(audio_bytes))


def run_workflow(excel_path: str, output_dir: str = None) -> tuple[list, list]:
    """
    Process one Excel file.
    Returns (results, still_failed) where:
      results      = [(filename, path, bytes), ...]
      still_failed = [(filename, error_str), ...]
    """
    print("\nSarvam TTS Workflow")
    print("===================")
    print(f"Excel file : {excel_path}")

    api_key = get_api_key()
    print(f"API key    : {'*' * 8}{api_key[-4:]}\n")

    print("Reading Excel sheet...")
    rows = read_excel(excel_path)
    print(f"  Rows read : {len(rows)}\n")

    if output_dir is None:
        output_dir = os.path.join(os.path.dirname(os.path.abspath(excel_path)), "output")

    results = []
    # Each entry: (text, lang, cfg, filename) — enough to retry
    failed_queue = []

    # --- First pass: all cells ---
    for row in rows:
        for lang, cfg in LANGUAGE_CONFIG.items():
            text         = row[lang]
            filename_raw = row[f"{lang}_filename"]

            if not filename_raw:
                print(f"  [SKIP]  {lang} filename is empty")
                continue
            if not text or text.lower() == "none":
                print(f"  [SKIP]  {lang} text is empty for file '{filename_raw}'")
                continue

            filename = safe_filename(filename_raw)
            if not filename.lower().endswith(".mp3"):
                filename += ".mp3"

            try:
                result = _try_one_cell(text, lang, cfg, filename, output_dir, api_key)
                results.append(result)
            except Exception as exc:
                print(f"FAILED\n    ERROR  : {exc}")
                failed_queue.append((text, lang, cfg, filename, str(exc)))

    # --- Retry pass: one more attempt for every failed cell ---
    still_failed = []
    if failed_queue:
        print(f"\n{'- ' * 25}")
        print(f"RETRY PASS — {len(failed_queue)} cell(s) failed, retrying each once...")
        print(f"{'- ' * 25}")
        time.sleep(RETRY_DELAY)

        for text, lang, cfg, filename, _ in failed_queue:
            try:
                result = _try_one_cell(text, lang, cfg, filename, output_dir, api_key)
                results.append(result)
            except Exception as exc:
                print(f"FAILED (retry)\n    ERROR  : {exc}")
                still_failed.append((filename, str(exc)))

    # --- Per-file summary ---
    print(f"\n{'=' * 50}")
    total = len(results) + len(still_failed)
    print(f"FILE SUMMARY: {len(results)}/{total} converted,  {len(still_failed)} still failed")
    print(f"Output dir: {output_dir}\n")

    if results:
        print("Successful:")
        for label, path, size in results:
            wav_name = label.replace(".mp3", ".wav")
            print(f"  [OK]  {wav_name:45s}  {size:>8,} bytes")

    if still_failed:
        print("\nStill failed after retry:")
        for label, err in still_failed:
            print(f"  [FAIL] {label}")
            print(f"         Reason: {err}")
    else:
        print("All TTS conversions completed successfully.")

    return results, still_failed


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python tts_workflow.py <path_to_excel.xlsx>")
        sys.exit(1)

    excel_file = sys.argv[1]
    if not os.path.isfile(excel_file):
        print(f"Error: File not found — {excel_file}")
        sys.exit(1)

    run_workflow(excel_file)
