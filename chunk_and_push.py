"""
chunk_and_push.py

Workflow:
1. Read a source .xlsx file.
2. Split it into chunks of N rows each, saving each chunk as its own .xlsx
   file inside an "input" folder.
3. For each chunked file (in order), POST it to a webhook as a multipart
   file upload, wait for the response, and save the returned file into an
   "output" folder.
4. Tracks progress so that if the script is re-run, files already pushed
   successfully are skipped (resume-safe).

Usage:
    python chunk_and_push.py --source path/to/source.xlsx --webhook-url https://your-n8n-webhook-url

Optional:
    --chunk-size 100        Number of rows per chunk (default 100)
    --input-dir input       Folder to store chunked input files
    --output-dir output     Folder to store webhook response files
    --sheet-name 0          Sheet name or index to read from source file
    --retries 3             Number of retry attempts per chunk on failure
    --timeout 120            Request timeout in seconds per chunk
"""

import argparse
import json
import logging
import mimetypes
import sys
import time
from pathlib import Path

import pandas as pd
import requests

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("chunk_and_push")


# --------------------------------------------------------------------------- #
# Step 1 + 2: Read source file and split into chunked xlsx files
# --------------------------------------------------------------------------- #
def split_into_chunks(source_path: Path, input_dir: Path, chunk_size: int, sheet_name=0) -> list[Path]:
    """
    Reads the source xlsx file and writes out chunked xlsx files of
    `chunk_size` rows each into input_dir.

    Returns the list of chunk file paths, in order.
    """
    log.info(f"Reading source file: {source_path}")
    df = pd.read_excel(source_path, sheet_name=sheet_name, dtype=str)
    # dtype=str avoids pandas silently mangling things like leading zeros,
    # long ID numbers, or date-looking strings. Remove dtype=str if you
    # need numeric types preserved instead.

    total_rows = len(df)
    if total_rows == 0:
        log.warning("Source file has no data rows. Nothing to chunk.")
        return []

    input_dir.mkdir(parents=True, exist_ok=True)

    chunk_paths = []
    num_chunks = (total_rows + chunk_size - 1) // chunk_size
    base_name = source_path.stem

    for i in range(num_chunks):
        start = i * chunk_size
        end = min(start + chunk_size, total_rows)
        chunk_df = df.iloc[start:end]

        chunk_filename = f"{base_name}_chunk_{i + 1:04d}.xlsx"
        chunk_path = input_dir / chunk_filename
        chunk_df.to_excel(chunk_path, index=False)
        chunk_paths.append(chunk_path)

    log.info(f"Split {total_rows} rows into {len(chunk_paths)} chunk file(s) of up to {chunk_size} rows each.")
    log.info(f"Chunk files written to: {input_dir.resolve()}")
    return chunk_paths


# --------------------------------------------------------------------------- #
# Step 3: Push each chunk file to the webhook, wait for response, save output
# --------------------------------------------------------------------------- #
def push_chunk_to_webhook(
    chunk_path: Path,
    webhook_url: str,
    output_dir: Path,
    retries: int,
    timeout: int,
    file_field_name: str = "file",
) -> bool:
    """
    Uploads a single chunk file to the webhook as multipart/form-data.
    Expects the webhook to respond with a file (binary attachment).
    Saves the response body to output_dir.

    Returns True on success, False if all retries failed.
    """
    mime_type, _ = mimetypes.guess_type(str(chunk_path))
    mime_type = mime_type or "application/octet-stream"

    attempt = 0
    while attempt < retries:
        attempt += 1
        try:
            log.info(f"Pushing '{chunk_path.name}' to webhook (attempt {attempt}/{retries})...")
            with open(chunk_path, "rb") as f:
                files = {file_field_name: (chunk_path.name, f, mime_type)}
                response = requests.post(webhook_url, files=files, timeout=timeout)

            if response.status_code >= 400:
                log.error(
                    f"Webhook returned HTTP {response.status_code} for '{chunk_path.name}'. "
                    f"Body (truncated): {response.text[:500]}"
                )
                time.sleep(min(2 ** attempt, 30))
                continue

            output_path = resolve_output_path(chunk_path, response, output_dir)
            output_dir.mkdir(parents=True, exist_ok=True)
            with open(output_path, "wb") as out_f:
                out_f.write(response.content)

            log.info(f"Saved webhook response for '{chunk_path.name}' -> '{output_path.name}'")
            return True

        except requests.exceptions.RequestException as exc:
            log.error(f"Request failed for '{chunk_path.name}' on attempt {attempt}: {exc}")
            time.sleep(min(2 ** attempt, 30))

    log.error(f"All {retries} attempt(s) failed for '{chunk_path.name}'. Skipping.")
    return False


def resolve_output_path(chunk_path: Path, response: requests.Response, output_dir: Path) -> Path:
    """
    Determines the filename to use when saving the webhook's response.
    Tries Content-Disposition header first, falls back to the chunk's
    original name with an '_output' suffix and a guessed extension from
    the response Content-Type.
    """
    content_disposition = response.headers.get("Content-Disposition", "")
    if "filename=" in content_disposition:
        filename = content_disposition.split("filename=")[-1].strip().strip('"').strip("'")
        if filename:
            return output_dir / filename

    content_type = response.headers.get("Content-Type", "")
    ext = mimetypes.guess_extension(content_type.split(";")[0].strip()) or ".xlsx"
    if ext == ".xls":  # mimetypes sometimes guesses .xls for excel types
        ext = ".xlsx"

    return output_dir / f"{chunk_path.stem}_output{ext}"


# --------------------------------------------------------------------------- #
# Progress tracking so re-running the script skips already-pushed chunks
# --------------------------------------------------------------------------- #
def load_progress(progress_file: Path) -> set[str]:
    if progress_file.exists():
        try:
            return set(json.loads(progress_file.read_text()))
        except (json.JSONDecodeError, OSError):
            log.warning(f"Could not read progress file '{progress_file}', starting fresh.")
    return set()


def save_progress(progress_file: Path, completed: set[str]) -> None:
    progress_file.write_text(json.dumps(sorted(completed), indent=2))


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    parser = argparse.ArgumentParser(description="Chunk an xlsx file and push each chunk to a webhook.")
    parser.add_argument("--source", required=True, help="Path to the source .xlsx file to read.")
    parser.add_argument("--webhook-url", required=True, help="n8n webhook URL to POST each chunk to.")
    parser.add_argument("--chunk-size", type=int, default=100, help="Rows per chunk (default: 100).")
    parser.add_argument("--input-dir", default="input", help="Folder for chunked input files (default: 'input').")
    parser.add_argument("--output-dir", default="output", help="Folder for webhook response files (default: 'output').")
    parser.add_argument("--sheet-name", default=0, help="Sheet name or index to read (default: first sheet).")
    parser.add_argument("--retries", type=int, default=3, help="Retry attempts per chunk on failure (default: 3).")
    parser.add_argument("--timeout", type=int, default=120, help="Per-request timeout in seconds (default: 120).")
    parser.add_argument("--file-field-name", default="file", help="Form-data field name n8n expects for the file (default: 'file').")
    parser.add_argument("--skip-chunking", action="store_true", help="Skip step 1/2 and push existing files already in --input-dir.")

    args = parser.parse_args()

    source_path = Path(args.source)
    input_dir = Path(args.input_dir)
    output_dir = Path(args.output_dir)
    progress_file = input_dir / ".progress.json"

    # --- Step 1 + 2: chunk the source file ---
    if args.skip_chunking:
        chunk_paths = sorted(input_dir.glob("*.xlsx"))
        if not chunk_paths:
            log.error(f"--skip-chunking was set but no .xlsx files found in '{input_dir}'.")
            sys.exit(1)
        log.info(f"Skipping chunking. Found {len(chunk_paths)} existing chunk file(s) in '{input_dir}'.")
    else:
        if not source_path.exists():
            log.error(f"Source file not found: {source_path}")
            sys.exit(1)
        chunk_paths = split_into_chunks(source_path, input_dir, args.chunk_size, args.sheet_name)

    if not chunk_paths:
        log.info("Nothing to push. Exiting.")
        return

    # --- Step 3: push each chunk file, in order, wait for response, save output ---
    completed = load_progress(progress_file)
    total = len(chunk_paths)
    success_count = 0
    failure_count = 0

    for idx, chunk_path in enumerate(chunk_paths, start=1):
        if chunk_path.name in completed:
            log.info(f"[{idx}/{total}] '{chunk_path.name}' already pushed successfully. Skipping.")
            success_count += 1
            continue

        log.info(f"[{idx}/{total}] Processing '{chunk_path.name}'")
        ok = push_chunk_to_webhook(
            chunk_path=chunk_path,
            webhook_url=args.webhook_url,
            output_dir=output_dir,
            retries=args.retries,
            timeout=args.timeout,
            file_field_name=args.file_field_name,
        )

        if ok:
            completed.add(chunk_path.name)
            save_progress(progress_file, completed)
            success_count += 1
        else:
            failure_count += 1

    log.info("=" * 60)
    log.info(f"Done. {success_count}/{total} chunk(s) succeeded, {failure_count}/{total} failed.")
    if failure_count > 0:
        log.info("Re-run the same command to retry only the failed chunks (progress is saved).")
        sys.exit(1)


if __name__ == "__main__":
    main()
