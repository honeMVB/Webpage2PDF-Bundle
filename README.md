# WebPage2PDF Bundle

**WebPage2PDF Bundle** (v2.2) is a Windows-focused desktop GUI tool that converts website URLs from a CSV file into PDF documents using `wkhtmltopdf`. You can merge all converted webpages into a single PDF or save each webpage as its own file, with configurable page size, orientation, margins, worker concurrency, and per-URL timeouts.

## Features

- **Automatic Setup:**
  - On first run, creates a `venv` folder next to `webpage2pdf_bundle.py`, installs `pypdf` only if missing (falling back gracefully if `PyPDF2` is already present), and relaunches itself inside that environment.
  - Pass `--no-bootstrap` if you manage your own Python environment.
- **Desktop GUI (`tkinter`):**
  - Browse for your CSV file, `wkhtmltopdf` executable, and output path or directory.
  - Toggle between merged output (one PDF) and separate output (one PDF per webpage).
  - Advanced options for page size (`A4`, `Letter`, `Legal`), orientation (`Portrait`, `Landscape`), margins (`0`–`200` mm), max workers (`1`–`16`), and per-URL timeout (`1`–`600` seconds).
- **Resilient CSV & URL Handling:**
  - Reads UTF-8 (with or without BOM) and falls back to `cp1252` for Windows Excel exports.
  - Skips blank rows, short rows, duplicate URLs, and invalid URLs with counts reported in the log.
  - Accepts only `http://` and `https://` URLs with a valid hostname.
- **Concurrent Conversion, Cancellation & Atomic Merging:**
  - Calls `wkhtmltopdf` directly with list arguments (`shell=False`) and `--disable-local-file-access`.
  - One failed or timed-out URL does not stop the rest of the batch.
  - Cancelling stops queued work and terminates active `wkhtmltopdf` subprocesses; closing the window during a run prompts before cancelling and cleaning up.
  - Merged output is written to a temporary file and atomically moved into place so an existing PDF is not corrupted if merging fails.
- **Logging & Privacy:**
  - Timestamped logs appear in the GUI and rotate in `conversion.log` (UTF-8, 2 MB max, 2 backups) next to the script.
  - URL credentials (`user:pass@`) and common sensitive query parameters (such as `token`, `api_key`, `password`, and `signature`) are redacted in log messages and error summaries.

## Requirements

- **Python 3.8+** with **Tkinter** (included with standard Windows/macOS Python installers; on Debian/Ubuntu, install `python3-tk`).
- **Python dependency:** `pypdf>=4.0.0` (listed in `requirements.txt`; installed automatically on first run unless `--no-bootstrap` is used).
- **`wkhtmltopdf`** binary installed locally.

## Installation

### 1. Install `wkhtmltopdf`

> **Note:** The upstream `wkhtmltopdf` project was archived on GitHub in January 2023 and is no longer actively developed. The final stable release is **0.12.6**.

- Download the **0.12.6** installer or archive from [wkhtmltopdf.org/downloads.html](https://wkhtmltopdf.org/downloads.html) or the packaging releases at [github.com/wkhtmltopdf/packaging/releases](https://github.com/wkhtmltopdf/packaging/releases).
- At startup, the tool automatically checks your `PATH` first, then standard locations:
  - **Windows:** `C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe`, then `C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe`
  - **macOS / Linux:** `/usr/local/bin/wkhtmltopdf`, `/usr/bin/wkhtmltopdf`, `/opt/homebrew/bin/wkhtmltopdf`
- If `wkhtmltopdf` is installed elsewhere, select it with the **Browse** button next to **wkhtmltopdf Path**.

### 2. Get the Repository Files

Clone the repository or download `webpage2pdf_bundle.py` and `requirements.txt` into the same folder.

### 3. Run the Tool

Double-click `webpage2pdf_bundle.py` on Windows, or launch it from a terminal:

```bash
python webpage2pdf_bundle.py
```

On first run, the script creates a `venv` folder next to `webpage2pdf_bundle.py`, installs `requirements.txt` dependencies if missing, and relaunches itself.

To use an existing environment without automatic venv creation:

```bash
pip install -r requirements.txt
python webpage2pdf_bundle.py --no-bootstrap
```

## Usage

1. **CSV File:** Browse to a CSV file containing `http://` or `https://` URLs.
   - Check **CSV has header row** to skip row 1.
   - Set **URL Column Index (0-based)** to the column containing URLs (`0` is the first column).
2. **wkhtmltopdf Path:** Verify the auto-detected path or browse to your `wkhtmltopdf` executable.
3. **Output Mode:**
   - **Merge all into one PDF:** Choose the destination `.pdf` file. If it already exists, you will be prompted before overwriting.
   - **Save each webpage separately:** Choose an output folder and naming scheme:
     - **Sequential with Timestamp** (`page_1_<timestamp>.pdf`, ...)
     - **Website Domain** (sanitized hostname, with numeric suffixes when names collide)
     - Existing files in the output directory are never overwritten; colliding names receive `_2`, `_3`, etc.
4. **Advanced Options** *(optional)*:
   - Adjust **Page Size**, **Orientation**, and **Margins (mm)**.
   - Set **Max Workers** (`1`–`16`) and per-URL **Timeout (sec)** (`1`–`600`).
5. **Start Conversion:** Monitor progress, ETA, and live log output. Click **Cancel** at any time to stop active worker processes cleanly.
6. **Review Results:** When a run finishes, the summary dialog distinguishes between full success, partial completion with errors, complete failure, and cancellation. Check the log area or `conversion.log` for per-URL details.

## Running Tests

The repository includes an offline `unittest` suite that mocks subprocesses, PDF merging, and GUI dialogs:

```bash
python -m unittest discover -s tests -v
```

![v2 2 webpage2pdf](https://github.com/user-attachments/assets/97eee773-fe5f-440a-a56c-3b27abcfddb9)
