from __future__ import annotations

import csv
import concurrent.futures
import importlib.util
import io
import logging
from logging.handlers import RotatingFileHandler
import math
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime
from typing import Callable, Dict, List, Optional, Sequence, Set, Tuple
from urllib.parse import parse_qsl, quote, urlsplit, urlunsplit

# Optional GUI import so core helpers remain importable and testable headlessly.
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:
    tk = None  # type: ignore[assignment]
    filedialog = None  # type: ignore[assignment]
    messagebox = None  # type: ignore[assignment]
    ttk = None  # type: ignore[assignment]

# =============================================================================
# Constants
# =============================================================================
APP_NAME = "WebPage2PDF Bundle"
APP_VERSION = "2.2.0"
MIN_PYTHON = (3, 8)

DEFAULT_TIMEOUT_SECONDS = 60
MIN_TIMEOUT_SECONDS = 1
MAX_TIMEOUT_SECONDS = 600

DEFAULT_MAX_WORKERS = 3
MIN_MAX_WORKERS = 1
MAX_MAX_WORKERS = 16

DEFAULT_MARGIN_MM = 10.0
MAX_MARGIN_MM = 200.0

DEFAULT_PAGE_SIZES = ("A4", "Letter", "Legal")
DEFAULT_ORIENTATIONS = ("Portrait", "Landscape")
CSV_ENCODINGS = ("utf-8-sig", "cp1252")
MAX_CSV_WARNINGS = 50
MAX_FILENAME_LENGTH = 80
PROCESS_TERMINATE_TIMEOUT = 1.5

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_LOG_FILE = os.path.join(SCRIPT_DIR, "conversion.log")
LOGGER_NAME = "webpage2pdf_bundle"
BOOTSTRAP_GUARD_ENV = "WEBPAGE2PDF_BOOTSTRAPPED"
REQUIRED_PACKAGE_SPEC = "pypdf>=4.0.0"

SENSITIVE_QUERY_KEYS = frozenset(
    {
        "token",
        "access_token",
        "refresh_token",
        "id_token",
        "auth",
        "authorization",
        "key",
        "api_key",
        "apikey",
        "x-api-key",
        "secret",
        "client_secret",
        "password",
        "passwd",
        "pwd",
        "sig",
        "signature",
        "session",
        "sessionid",
        "sid",
        "cookie",
        "credential",
        "credentials",
        "jwt",
        "bearer",
    }
)

WINDOWS_RESERVED_NAMES = frozenset(
    {"CON", "PRN", "AUX", "NUL"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)

_ILLEGAL_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_CONTROL_CHAR_RE = re.compile(r"[\x00-\x1f\x7f]")
_EMBEDDED_URL_RE = re.compile(r"https?://[^\s'\"<>]+", re.IGNORECASE)
_URL_USERINFO_RE = re.compile(r"(https?://)[^/@\s]+@", re.IGNORECASE)
_MULTI_UNDERSCORE_RE = re.compile(r"_+")


# =============================================================================
# Data Models
# =============================================================================
@dataclass
class CsvLoadResult:
    urls: List[str] = field(default_factory=list)
    encoding_used: str = ""
    skipped_blank: int = 0
    skipped_short: int = 0
    skipped_invalid: int = 0
    skipped_duplicates: int = 0
    warnings: List[str] = field(default_factory=list)


@dataclass
class UrlResult:
    index: int
    url: str
    output_path: str
    success: bool
    error: Optional[str] = None
    cancelled: bool = False


@dataclass
class MergeResult:
    success: bool
    output_path: str
    merged_count: int = 0
    failed_entries: List[Tuple[int, str, str]] = field(default_factory=list)
    error: Optional[str] = None
    cancelled: bool = False


# =============================================================================
# Environment & Bootstrap Helpers
# =============================================================================
def check_python_version(version_info: Optional[Sequence[int]] = None) -> None:
    """Ensure the interpreter meets the minimum supported Python version."""
    info = tuple(version_info if version_info is not None else sys.version_info)
    if info[:2] < MIN_PYTHON:
        raise RuntimeError(
            f"Python {MIN_PYTHON[0]}.{MIN_PYTHON[1]}+ is required, "
            f"but Python {info[0]}.{info[1]} was detected."
        )


def is_in_venv() -> bool:
    """Return True when running inside a Python virtual environment."""
    return (
        getattr(sys, "real_prefix", None) is not None
        or sys.prefix != sys.base_prefix
    )


def get_venv_paths(base_dir: str, is_windows: Optional[bool] = None) -> Tuple[str, str, str]:
    """Return (venv_dir, python_executable, pip_executable) for base_dir."""
    nt = (os.name == "nt") if is_windows is None else is_windows
    venv_dir = os.path.join(base_dir, "venv")
    if nt:
        return (
            venv_dir,
            os.path.join(venv_dir, "Scripts", "python.exe"),
            os.path.join(venv_dir, "Scripts", "pip.exe"),
        )
    return (
        venv_dir,
        os.path.join(venv_dir, "bin", "python"),
        os.path.join(venv_dir, "bin", "pip"),
    )


def missing_dependencies() -> List[str]:
    """Return pip package specs for missing runtime dependencies."""
    has_pypdf = importlib.util.find_spec("pypdf") is not None
    has_pypdf2 = importlib.util.find_spec("PyPDF2") is not None
    if not has_pypdf and not has_pypdf2:
        return [REQUIRED_PACKAGE_SPEC]
    return []


def _format_setup_error(action: str, exc: BaseException) -> str:
    detail = str(exc)
    if isinstance(exc, subprocess.CalledProcessError):
        stderr = (exc.stderr or "").strip()
        stdout = (exc.stdout or "").strip()
        extra = stderr or stdout
        if extra:
            detail = f"exit code {exc.returncode}: {extra}"
        else:
            detail = f"exit code {exc.returncode}"
    return (
        f"Setup failed while {action}: {detail}\n"
        f"You can install dependencies manually with:\n"
        f"  pip install -r requirements.txt\n"
        f"Or run this script with --no-bootstrap inside your own environment."
    )


def _install_packages(pip_executable: str, packages: Sequence[str]) -> None:
    if not packages:
        return
    if not os.path.isfile(pip_executable):
        raise FileNotFoundError(
            f"pip executable not found at '{pip_executable}'. "
            "If the 'venv' folder is incomplete or corrupted, delete it and try again."
        )
    try:
        subprocess.run(
            [pip_executable, "install", *packages],
            check=True,
            shell=False,
            capture_output=True,
            text=True,
        )
    except (subprocess.CalledProcessError, OSError) as exc:
        raise RuntimeError(_format_setup_error("installing dependencies", exc)) from exc


def bootstrap_venv(
    argv: Optional[Sequence[str]] = None,
    base_dir: Optional[str] = None,
    script_path: Optional[str] = None,
) -> Optional[int]:
    """
    Create/use a virtual environment next to this script, install missing
    dependencies only when needed, and relaunch inside the venv.

    Returns None to continue execution in the current process, or an integer
    exit code when the script was relaunched in the venv.
    """
    args = list(sys.argv[1:] if argv is None else argv)
    check_python_version()

    if "--no-bootstrap" in args:
        return None

    # Already inside a venv or already relaunched once: avoid infinite loops.
    if is_in_venv() or os.environ.get(BOOTSTRAP_GUARD_ENV) == "1":
        deps = missing_dependencies()
        if deps:
            # Use current interpreter's `-m pip` so it works across conda/venv layouts.
            try:
                subprocess.run(
                    [sys.executable, "-m", "pip", "install", *deps],
                    check=True,
                    shell=False,
                    capture_output=True,
                    text=True,
                )
            except (subprocess.CalledProcessError, OSError) as exc:
                raise RuntimeError(
                    _format_setup_error("installing missing dependencies", exc)
                ) from exc
        return None

    target_dir = base_dir if base_dir is not None else SCRIPT_DIR
    target_script = script_path if script_path is not None else os.path.abspath(__file__)
    venv_dir, python_exe, pip_exe = get_venv_paths(target_dir)

    if not os.path.exists(venv_dir):
        print(f"Creating virtual environment at: {venv_dir}")
        try:
            subprocess.run(
                [sys.executable, "-m", "venv", venv_dir],
                check=True,
                shell=False,
                capture_output=True,
                text=True,
            )
        except (subprocess.CalledProcessError, OSError) as exc:
            raise RuntimeError(
                _format_setup_error("creating the virtual environment", exc)
            ) from exc

    if not os.path.isfile(python_exe):
        raise RuntimeError(
            f"Virtual environment Python executable not found at '{python_exe}'. "
            "Delete the 'venv' folder and run again, or use --no-bootstrap."
        )

    # Check missing dependencies inside the target venv before hitting pip/PyPI.
    check_cmd = [
        python_exe,
        "-c",
        (
            "import importlib.util, sys; "
            "ok = importlib.util.find_spec('pypdf') is not None "
            "or importlib.util.find_spec('PyPDF2') is not None; "
            "sys.exit(0 if ok else 1)"
        ),
    ]
    dep_check = subprocess.run(check_cmd, shell=False, capture_output=True, text=True)
    if dep_check.returncode != 0:
        print(f"Installing required dependency ({REQUIRED_PACKAGE_SPEC})...")
        _install_packages(pip_exe, [REQUIRED_PACKAGE_SPEC])

    env = os.environ.copy()
    env[BOOTSTRAP_GUARD_ENV] = "1"
    print("Relaunching in virtual environment...")
    try:
        result = subprocess.run(
            [python_exe, target_script, *args],
            env=env,
            shell=False,
        )
    except OSError as exc:
        raise RuntimeError(
            _format_setup_error("relaunching in the virtual environment", exc)
        ) from exc
    return result.returncode


# =============================================================================
# Logging & Sanitization Helpers
# =============================================================================
def sanitize_url_for_log(url: str) -> str:
    """Redact userinfo and sensitive query parameter values from a URL."""
    cleaned = _CONTROL_CHAR_RE.sub("", url or "")
    try:
        parts = urlsplit(cleaned)
    except ValueError:
        return _URL_USERINFO_RE.sub(r"\1***@", cleaned)

    netloc = parts.netloc
    if "@" in netloc:
        _, host_part = netloc.rsplit("@", 1)
        netloc = f"***@{host_part}"

    query = parts.query
    if query:
        pairs = parse_qsl(query, keep_blank_values=True)
        encoded_parts = []
        for k, v in pairs:
            enc_k = quote(k, safe="")
            if k.lower() in SENSITIVE_QUERY_KEYS:
                encoded_parts.append(f"{enc_k}=***")
            else:
                encoded_parts.append(f"{enc_k}={quote(v, safe='')}")
        query = "&".join(encoded_parts)

    return urlunsplit((parts.scheme, netloc, parts.path, query, parts.fragment))


def sanitize_log_text(text: str, max_length: int = 500) -> str:
    """Redact URL credentials/tokens, strip CR/LF control chars, and truncate."""
    if not text:
        return ""
    sanitized = _EMBEDDED_URL_RE.sub(lambda m: sanitize_url_for_log(m.group(0)), text)
    sanitized = _CONTROL_CHAR_RE.sub(" ", sanitized)
    sanitized = " ".join(sanitized.split())
    if len(sanitized) > max_length:
        return sanitized[: max_length - 3] + "..."
    return sanitized


def configure_logging(log_path: str = DEFAULT_LOG_FILE) -> logging.Logger:
    """Configure UTF-8 rotating file logging idempotently."""
    logger = logging.getLogger(LOGGER_NAME)
    logger.setLevel(logging.INFO)
    if logger.handlers:
        return logger

    try:
        log_dir = os.path.dirname(os.path.abspath(log_path))
        if log_dir:
            os.makedirs(log_dir, exist_ok=True)
        handler = RotatingFileHandler(
            log_path,
            maxBytes=2 * 1024 * 1024,
            backupCount=2,
            encoding="utf-8",
        )
        handler.setFormatter(
            logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")
        )
        logger.addHandler(handler)
    except OSError as exc:
        print(
            f"Warning: Could not open log file '{log_path}': {exc}",
            file=sys.stderr,
        )
        logger.addHandler(logging.NullHandler())
    return logger


# =============================================================================
# URL, CSV, Validation & Filename Helpers
# =============================================================================
def validate_url(raw_url: str) -> Tuple[bool, str, str]:
    """Validate an HTTP(S) URL. Returns (is_valid, normalized_url, reason)."""
    if raw_url is None:
        return False, "", "Empty URL"
    url = raw_url.strip()
    if not url:
        return False, "", "Empty URL"
    if url.startswith("-"):
        return False, "", "URL cannot start with '-'"
    if _CONTROL_CHAR_RE.search(url) or any(ch.isspace() for ch in url):
        return False, "", "URL contains whitespace or control characters"

    try:
        parsed = urlsplit(url)
    except ValueError as exc:
        return False, "", f"Malformed URL: {exc}"

    scheme = parsed.scheme.lower()
    if scheme not in ("http", "https"):
        return False, "", f"Unsupported URL scheme '{scheme or 'none'}' (only http/https allowed)"
    if not parsed.hostname:
        return False, "", "URL is missing a hostname"
    try:
        # Triggers ValueError on invalid port numbers like :abc or :99999
        _ = parsed.port
    except ValueError:
        return False, "", "URL contains an invalid port"

    return True, url, ""


def _append_warning(warnings: List[str], message: str) -> None:
    if len(warnings) < MAX_CSV_WARNINGS:
        warnings.append(message)


def read_urls_from_csv(
    csv_path: str,
    has_header: bool = False,
    column_index: int = 0,
) -> CsvLoadResult:
    """Read, validate, and deduplicate HTTP(S) URLs from a CSV file."""
    if column_index < 0:
        raise ValueError("URL column index must be 0 or greater.")
    if not os.path.isfile(csv_path):
        raise FileNotFoundError(f"CSV file not found: '{csv_path}'")

    raw_bytes: bytes
    with open(csv_path, "rb") as fh:
        raw_bytes = fh.read()

    if b"\x00" in raw_bytes:
        raise ValueError(
            "CSV file contains NUL bytes (it may be binary or UTF-16 encoded). "
            "Please re-save it as UTF-8 CSV."
        )

    text: Optional[str] = None
    encoding_used = ""
    last_decode_error: Optional[UnicodeDecodeError] = None
    for enc in CSV_ENCODINGS:
        try:
            text = raw_bytes.decode(enc)
            encoding_used = enc
            break
        except UnicodeDecodeError as exc:
            last_decode_error = exc

    if text is None:
        raise ValueError(
            f"Could not decode CSV file using {', '.join(CSV_ENCODINGS)}: {last_decode_error}"
        )

    result = CsvLoadResult(encoding_used=encoding_used)
    seen: Set[str] = set()

    try:
        reader = csv.reader(io.StringIO(text, newline=""))
        for row_num, row in enumerate(reader, start=1):
            if row_num == 1 and has_header:
                continue
            # Completely blank row or whitespace-only row
            if not row or all(not cell.strip() for cell in row):
                result.skipped_blank += 1
                continue
            if len(row) <= column_index:
                result.skipped_short += 1
                _append_warning(
                    result.warnings,
                    f"Row {row_num}: skipped (has {len(row)} column(s), expected index {column_index}).",
                )
                continue
            cell = row[column_index].strip()
            if not cell:
                result.skipped_blank += 1
                continue
            is_valid, normalized, reason = validate_url(cell)
            if not is_valid:
                result.skipped_invalid += 1
                _append_warning(
                    result.warnings,
                    f"Row {row_num}: skipped invalid URL '{sanitize_log_text(cell, 120)}' ({reason}).",
                )
                continue
            if normalized in seen:
                result.skipped_duplicates += 1
                _append_warning(
                    result.warnings,
                    f"Row {row_num}: skipped duplicate URL '{sanitize_url_for_log(normalized)}'.",
                )
                continue
            seen.add(normalized)
            result.urls.append(normalized)
    except csv.Error as exc:
        raise ValueError(f"Malformed CSV file: {exc}") from exc

    return result


def sanitize_filename(
    name: str,
    fallback: str = "page",
    max_length: int = MAX_FILENAME_LENGTH,
) -> str:
    """Return a cross-platform safe filename stem without extension."""
    cleaned = _ILLEGAL_FILENAME_RE.sub("_", (name or "").strip())
    cleaned = _MULTI_UNDERSCORE_RE.sub("_", cleaned)
    cleaned = cleaned.strip(" ._")
    if not cleaned:
        cleaned = fallback
    if len(cleaned) > max_length:
        cleaned = cleaned[:max_length].rstrip(" ._") or fallback
    stem_check = cleaned.split(".", 1)[0].upper()
    if stem_check in WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    return cleaned


def domain_basename(url: str) -> str:
    """Extract a sanitized filename stem from a URL's hostname."""
    try:
        parsed = urlsplit(url)
        host = parsed.hostname or ""
    except ValueError:
        host = ""
    if host.lower().startswith("www."):
        host = host[4:]
    return sanitize_filename(host, fallback="page")


def resolve_unique_path(
    directory: str,
    stem: str,
    ext: str = ".pdf",
    used_paths: Optional[Set[str]] = None,
) -> str:
    """Return a path in directory that neither exists on disk nor collides in used_paths."""
    safe_stem = sanitize_filename(stem)
    suffix_ext = ext if ext.startswith(".") else f".{ext}"
    counter = 1
    while True:
        candidate_stem = safe_stem if counter == 1 else f"{safe_stem}_{counter}"
        candidate = os.path.join(directory, f"{candidate_stem}{suffix_ext}")
        key = os.path.normcase(os.path.abspath(candidate))
        in_use = used_paths is not None and key in used_paths
        if not in_use and not os.path.exists(candidate):
            if used_paths is not None:
                used_paths.add(key)
            return candidate
        counter += 1


def check_directory_writable(directory: str) -> Tuple[bool, str]:
    """Verify that directory exists and accepts new files."""
    if not os.path.isdir(directory):
        return False, f"Directory does not exist: '{directory}'"
    try:
        fd, probe_path = tempfile.mkstemp(prefix=".w2p_write_test_", dir=directory)
        os.close(fd)
        os.remove(probe_path)
    except OSError as exc:
        return False, f"Directory is not writable ('{directory}'): {exc}"
    return True, ""


def validate_output_destination(
    mode: str,
    output_pdf: str,
    output_dir: str,
) -> Tuple[bool, str, str]:
    """Validate and prepare the output destination. Returns (ok, resolved_path, error)."""
    if mode == "merged":
        target = (output_pdf or "").strip()
        if not target:
            return False, "", "Please specify an output PDF file path."
        abs_target = os.path.abspath(target)
        if os.path.isdir(abs_target):
            return False, "", f"Output PDF path is a directory: '{target}'"
        parent = os.path.dirname(abs_target)
        try:
            os.makedirs(parent, exist_ok=True)
        except OSError as exc:
            return False, "", f"Cannot create output folder '{parent}': {exc}"
        ok, err = check_directory_writable(parent)
        if not ok:
            return False, "", err
        return True, abs_target, ""

    target_dir = (output_dir or "").strip()
    if not target_dir:
        return False, "", "Please choose an output directory for separate PDFs."
    abs_dir = os.path.abspath(target_dir)
    if os.path.exists(abs_dir) and not os.path.isdir(abs_dir):
        return False, "", f"Output directory path is a file, not a folder: '{target_dir}'"
    try:
        os.makedirs(abs_dir, exist_ok=True)
    except OSError as exc:
        return False, "", f"Cannot create output directory '{target_dir}': {exc}"
    ok, err = check_directory_writable(abs_dir)
    if not ok:
        return False, "", err
    return True, abs_dir, ""


def validate_margin(raw_value: str, label: str) -> float:
    """Parse and validate a margin in millimeters."""
    text = (raw_value or "").strip()
    try:
        value = float(text)
    except ValueError as exc:
        raise ValueError(f"{label} must be a numeric value.") from exc
    if not math.isfinite(value):
        raise ValueError(f"{label} must be a finite number.")
    if value < 0 or value > MAX_MARGIN_MM:
        raise ValueError(f"{label} must be between 0 and {int(MAX_MARGIN_MM)} mm.")
    return value


def validate_int_range(raw_value: str, label: str, min_val: int, max_val: int) -> int:
    """Parse and validate an integer within [min_val, max_val]."""
    text = (raw_value or "").strip()
    try:
        value = int(text)
    except ValueError as exc:
        raise ValueError(f"{label} must be a whole number.") from exc
    if value < min_val or value > max_val:
        raise ValueError(f"{label} must be between {min_val} and {max_val}.")
    return value


def format_eta(seconds: Optional[float]) -> str:
    """Format remaining seconds as a human-readable string."""
    if seconds is None or not math.isfinite(seconds) or seconds < 0:
        return "Calculating..."
    total = int(round(seconds))
    if total < 60:
        return f"{total} sec"
    minutes, secs = divmod(total, 60)
    if minutes < 60:
        return f"{minutes}m {secs:02d}s"
    hours, mins = divmod(minutes, 60)
    return f"{hours}h {mins:02d}m {secs:02d}s"


# =============================================================================
# wkhtmltopdf Discovery, Command Building & Execution
# =============================================================================
def discover_wkhtmltopdf() -> str:
    """Locate wkhtmltopdf via PATH or standard install locations."""
    found = shutil.which("wkhtmltopdf")
    if found and os.path.isfile(found):
        return found

    if os.name == "nt":
        candidates = (
            r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe",
            r"C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe",
        )
        fallback = candidates[0]
    else:
        candidates = (
            "/usr/local/bin/wkhtmltopdf",
            "/usr/bin/wkhtmltopdf",
            "/opt/homebrew/bin/wkhtmltopdf",
        )
        fallback = candidates[0]

    for path in candidates:
        if os.path.isfile(path):
            return path
    return fallback


def validate_wkhtmltopdf_path(path: str) -> Tuple[bool, str]:
    """Validate that wkhtmltopdf points to an existing executable file."""
    cleaned = (path or "").strip()
    if not cleaned:
        return False, "Please select a valid wkhtmltopdf executable path."
    if not os.path.isfile(cleaned):
        return False, f"wkhtmltopdf executable not found: '{cleaned}'"
    if os.name != "nt" and not os.access(cleaned, os.X_OK):
        return False, f"wkhtmltopdf file is not executable: '{cleaned}'"
    return True, ""


def _format_mm(value: float) -> str:
    if value.is_integer():
        return f"{int(value)}mm"
    return f"{value:g}mm"


def build_wkhtmltopdf_command(
    wk_path: str,
    url: str,
    output_path: str,
    options: Dict[str, object],
) -> List[str]:
    """Build a safe argv list (no shell) for wkhtmltopdf."""
    is_valid, normalized_url, reason = validate_url(url)
    if not is_valid:
        raise ValueError(f"Invalid URL: {reason}")

    page_size = str(options.get("page-size", "A4"))
    orientation = str(options.get("orientation", "Portrait"))
    if page_size not in DEFAULT_PAGE_SIZES:
        page_size = "A4"
    if orientation not in DEFAULT_ORIENTATIONS:
        orientation = "Portrait"

    cmd = [
        wk_path,
        "--quiet",
        "--disable-local-file-access",
        "--load-error-handling",
        "abort",
        "--load-media-error-handling",
        "ignore",
        "--page-size",
        page_size,
        "--orientation",
        orientation,
        "--margin-top",
        _format_mm(float(options.get("margin-top", DEFAULT_MARGIN_MM))),
        "--margin-bottom",
        _format_mm(float(options.get("margin-bottom", DEFAULT_MARGIN_MM))),
        "--margin-left",
        _format_mm(float(options.get("margin-left", DEFAULT_MARGIN_MM))),
        "--margin-right",
        _format_mm(float(options.get("margin-right", DEFAULT_MARGIN_MM))),
        normalized_url,
        output_path,
    ]
    return cmd


def classify_wkhtmltopdf_error(returncode: int, stderr: str) -> str:
    """Turn wkhtmltopdf exit code and stderr into an actionable message."""
    clean_err = sanitize_log_text(stderr, max_length=300)
    low = clean_err.lower()

    if any(k in low for k in ("ssl", "tls", "certificate", "handshake failed")):
        return f"TLS/SSL error: {clean_err or f'exit code {returncode}'}"
    if "redirect" in low:
        return f"Redirect error: {clean_err or f'exit code {returncode}'}"
    if "hostnotfounderror" in low or "host not found" in low:
        return f"Host not found (DNS error): {clean_err}"
    if "contentnotfounderror" in low or "404" in low:
        return f"Page not found (HTTP 404): {clean_err}"
    if "authenticationrequirederror" in low or "401" in low:
        return f"Authentication required (HTTP 401): {clean_err}"
    if "contentaccessdenied" in low or "403" in low:
        return f"Access denied (HTTP 403): {clean_err}"
    if "internalservererror" in low or "500" in low:
        return f"Server error (HTTP 5xx): {clean_err}"
    if "connectionrefusederror" in low or "connection refused" in low:
        return f"Connection refused: {clean_err}"
    if "timeout" in low or "timed out" in low:
        return f"Connection timed out: {clean_err}"
    if clean_err:
        return f"wkhtmltopdf failed (exit code {returncode}): {clean_err}"
    return f"wkhtmltopdf failed (exit code {returncode})."


def is_valid_pdf(path: str) -> bool:
    """Return True if path exists and starts with a PDF header."""
    try:
        if not os.path.isfile(path) or os.path.getsize(path) < 8:
            return False
        with open(path, "rb") as fh:
            return fh.read(5) == b"%PDF-"
    except OSError:
        return False


def _remove_file_quietly(path: str) -> None:
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def _terminate_process(proc: subprocess.Popen) -> None:
    """Terminate a subprocess gently, falling back to kill if needed."""
    try:
        if proc.poll() is not None:
            return
        proc.terminate()
        try:
            proc.wait(timeout=PROCESS_TERMINATE_TIMEOUT)
        except subprocess.TimeoutExpired:
            if proc.poll() is None:
                proc.kill()
                try:
                    proc.wait(timeout=PROCESS_TERMINATE_TIMEOUT)
                except subprocess.TimeoutExpired:
                    pass
    except OSError:
        pass


def _subprocess_creationflags() -> int:
    if os.name == "nt":
        return int(getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return 0


class ConversionJob:
    """Tracks cancellation state and active wkhtmltopdf processes for one run."""

    def __init__(self, logger: Optional[logging.Logger] = None) -> None:
        self.cancel_event = threading.Event()
        self._lock = threading.Lock()
        self._active_procs: Set[subprocess.Popen] = set()
        self._logger = logger or logging.getLogger(LOGGER_NAME)

    def register_process(self, proc: subprocess.Popen) -> bool:
        """Register proc; returns False (without keeping it) if already cancelled."""
        with self._lock:
            if self.cancel_event.is_set():
                return False
            self._active_procs.add(proc)
            return True

    def unregister_process(self, proc: subprocess.Popen) -> None:
        with self._lock:
            self._active_procs.discard(proc)

    def active_process_count(self) -> int:
        with self._lock:
            return len(self._active_procs)

    def cancel(self) -> None:
        """Signal cancellation and terminate all active child processes."""
        self.cancel_event.set()
        with self._lock:
            procs = list(self._active_procs)
        for proc in procs:
            _terminate_process(proc)

    def run_url(
        self,
        wk_path: str,
        url: str,
        index: int,
        options: Dict[str, object],
        output_path: str,
        timeout: int = DEFAULT_TIMEOUT_SECONDS,
        popen_factory: Optional[Callable[..., subprocess.Popen]] = None,
    ) -> UrlResult:
        """Convert a single URL to PDF with timeout, cancel support, and validation."""
        if self.cancel_event.is_set():
            return UrlResult(index, url, output_path, False, "Cancelled", cancelled=True)

        try:
            cmd = build_wkhtmltopdf_command(wk_path, url, output_path, options)
        except ValueError as exc:
            return UrlResult(index, url, output_path, False, str(exc))

        proc: Optional[subprocess.Popen] = None
        try:
            popen_kwargs: Dict[str, object] = {
                "shell": False,
                "stdout": subprocess.PIPE,
                "stderr": subprocess.PIPE,
                "text": True,
                "encoding": "utf-8",
                "errors": "replace",
            }
            flags = _subprocess_creationflags()
            if flags:
                popen_kwargs["creationflags"] = flags

            factory = popen_factory if popen_factory is not None else subprocess.Popen
            proc = factory(cmd, **popen_kwargs)
            if not self.register_process(proc):
                _terminate_process(proc)
                _remove_file_quietly(output_path)
                return UrlResult(index, url, output_path, False, "Cancelled", cancelled=True)

            try:
                _, stderr = proc.communicate(timeout=timeout)
            except subprocess.TimeoutExpired:
                _terminate_process(proc)
                try:
                    proc.communicate(timeout=1.0)
                except (subprocess.TimeoutExpired, OSError, ValueError):
                    pass
                _remove_file_quietly(output_path)
                if self.cancel_event.is_set():
                    return UrlResult(index, url, output_path, False, "Cancelled", cancelled=True)
                return UrlResult(
                    index, url, output_path, False, f"Timed out after {timeout}s."
                )

            if self.cancel_event.is_set():
                _remove_file_quietly(output_path)
                return UrlResult(index, url, output_path, False, "Cancelled", cancelled=True)

            returncode = proc.returncode
            if returncode != 0:
                _remove_file_quietly(output_path)
                err_msg = classify_wkhtmltopdf_error(returncode, stderr or "")
                return UrlResult(index, url, output_path, False, err_msg)

            if not is_valid_pdf(output_path):
                _remove_file_quietly(output_path)
                detail = sanitize_log_text(stderr or "", max_length=200)
                msg = "wkhtmltopdf did not produce a valid PDF file."
                if detail:
                    msg = f"{msg} ({detail})"
                return UrlResult(index, url, output_path, False, msg)

            return UrlResult(index, url, output_path, True)

        except OSError as exc:
            _remove_file_quietly(output_path)
            return UrlResult(
                index,
                url,
                output_path,
                False,
                f"Failed to launch wkhtmltopdf: {sanitize_log_text(str(exc), 200)}",
            )
        except Exception as exc:
            _remove_file_quietly(output_path)
            safe_url = sanitize_url_for_log(url)
            self._logger.exception("Unexpected error processing URL %s", safe_url)
            return UrlResult(
                index,
                url,
                output_path,
                False,
                f"Unexpected error: {sanitize_log_text(str(exc), 200)}",
            )
        finally:
            if proc is not None:
                self.unregister_process(proc)


# =============================================================================
# PDF Merging
# =============================================================================
def _create_pdf_merger():
    """Return a PdfWriter (pypdf) or fallback PdfMerger (PyPDF2) instance."""
    try:
        from pypdf import PdfWriter  # type: ignore[import-not-found]

        return PdfWriter()
    except ImportError:
        try:
            from PyPDF2 import PdfMerger  # type: ignore[import-not-found]

            return PdfMerger()
        except ImportError as exc:
            raise RuntimeError(
                "Missing PDF library. Install 'pypdf' with: pip install -r requirements.txt"
            ) from exc


def merge_pdfs(
    pdf_entries: Sequence[Tuple[int, str, str]],
    output_pdf: str,
    cancel_event: Optional[threading.Event] = None,
    merger_factory: Optional[Callable[[], object]] = None,
) -> MergeResult:
    """
    Merge valid PDF files into output_pdf atomically via a temporary file.
    Each entry is (index, url, pdf_path). Corrupt individual files are skipped
    and recorded in failed_entries so valid pages are preserved.
    """
    result = MergeResult(success=False, output_path=output_pdf)
    sorted_entries = sorted(pdf_entries, key=lambda item: item[0])

    merger = None
    tmp_path: Optional[str] = None
    try:
        factory = merger_factory if merger_factory is not None else _create_pdf_merger
        merger = factory()
        for idx, url, pdf_path in sorted_entries:
            if cancel_event is not None and cancel_event.is_set():
                result.cancelled = True
                result.error = "Cancelled by user."
                return result
            if not is_valid_pdf(pdf_path):
                result.failed_entries.append((idx, url, "Missing or invalid PDF file."))
                continue
            try:
                merger.append(pdf_path)  # type: ignore[attr-defined]
                result.merged_count += 1
            except Exception as exc:
                result.failed_entries.append(
                    (idx, url, f"Could not append PDF: {sanitize_log_text(str(exc), 200)}")
                )

        if result.merged_count == 0:
            result.error = "No valid PDF pages were available to merge."
            return result

        if cancel_event is not None and cancel_event.is_set():
            result.cancelled = True
            result.error = "Cancelled by user."
            return result

        abs_output = os.path.abspath(output_pdf)
        dest_dir = os.path.dirname(abs_output)
        os.makedirs(dest_dir, exist_ok=True)
        fd, tmp_path = tempfile.mkstemp(prefix=".merge_", suffix=".pdf", dir=dest_dir)
        os.close(fd)

        with open(tmp_path, "wb") as out_fh:
            merger.write(out_fh)  # type: ignore[attr-defined]

        if not is_valid_pdf(tmp_path):
            raise OSError("Merged output file was empty or invalid.")

        if cancel_event is not None and cancel_event.is_set():
            result.cancelled = True
            result.error = "Cancelled by user."
            return result

        os.replace(tmp_path, abs_output)
        tmp_path = None
        result.output_path = abs_output
        result.success = True
        return result
    except Exception as exc:
        result.error = f"Error merging PDFs: {sanitize_log_text(str(exc), 300)}"
        return result
    finally:
        if merger is not None:
            close_fn = getattr(merger, "close", None)
            if callable(close_fn):
                try:
                    close_fn()
                except Exception:
                    pass
        if tmp_path is not None:
            _remove_file_quietly(tmp_path)


# =============================================================================
# Simple Tooltip Class for Tkinter Widgets
# =============================================================================
class ToolTip:
    def __init__(self, widget, text: str = "widget info") -> None:
        self.widget = widget
        self.text = text
        self.tipwindow = None
        self.id = None
        widget.bind("<Enter>", self.enter)
        widget.bind("<Leave>", self.leave)
        widget.bind("<Destroy>", self.on_destroy)

    def enter(self, event=None) -> None:
        self.schedule()

    def leave(self, event=None) -> None:
        self.unschedule()
        self.hidetip()

    def on_destroy(self, event=None) -> None:
        self.unschedule()
        self.hidetip()

    def schedule(self) -> None:
        self.unschedule()
        if not self.widget.winfo_exists():
            return
        self.id = self.widget.after(500, self.showtip)

    def unschedule(self) -> None:
        id_ = self.id
        self.id = None
        if id_:
            try:
                if self.widget.winfo_exists():
                    self.widget.after_cancel(id_)
            except tk.TclError:
                pass

    def showtip(self, event=None) -> None:
        if self.tipwindow or not self.text:
            return
        try:
            if not self.widget.winfo_exists():
                return
            x = self.widget.winfo_rootx() + 20
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 1
            self.tipwindow = tw = tk.Toplevel(self.widget)
            tw.wm_overrideredirect(1)
            tw.wm_geometry(f"+{x}+{y}")
            label = tk.Label(
                tw,
                text=self.text,
                justify=tk.LEFT,
                background="#ffffe0",
                relief=tk.SOLID,
                borderwidth=1,
                font=("tahoma", "8", "normal"),
            )
            label.pack(ipadx=1)
        except tk.TclError:
            self.hidetip()

    def hidetip(self) -> None:
        tw = self.tipwindow
        self.tipwindow = None
        if tw:
            try:
                tw.destroy()
            except tk.TclError:
                pass


# =============================================================================
# Main Application Class
# =============================================================================
class WebPage2PDFBundle:
    def __init__(self, root) -> None:
        self.root = root
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.logger = logging.getLogger(LOGGER_NAME)
        self.start_time: Optional[float] = None
        self.advanced_visible = tk.BooleanVar(master=self.root, value=True)
        self._ui_queue: "queue.Queue[Tuple[str, object]]" = queue.Queue()
        self._active_job: Optional[ConversionJob] = None
        self._worker_thread: Optional[threading.Thread] = None
        self._closing = False
        self._drain_after_id: Optional[str] = None

        self.setup_gui()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._schedule_queue_drain()

    def setup_gui(self) -> None:
        # Row 0: CSV File Selection
        tk.Label(self.root, text="CSV File:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.csv_entry = tk.Entry(self.root, width=50)
        self.csv_entry.grid(row=0, column=1, padx=5, pady=5)
        tk.Button(self.root, text="Browse", command=self.browse_csv).grid(
            row=0, column=2, padx=5, pady=5
        )

        # Row 1: CSV Options with Help Icons
        self.csv_header_var = tk.BooleanVar(master=self.root, value=False)
        self.header_check = tk.Checkbutton(
            self.root, text="CSV has header row", variable=self.csv_header_var
        )
        self.header_check.grid(row=1, column=0, padx=5, pady=5, sticky="w")
        header_help = tk.Label(self.root, text="?", fg="blue", cursor="question_arrow")
        header_help.grid(row=1, column=1, padx=5, pady=5, sticky="w")
        ToolTip(
            header_help,
            "If your CSV file includes a header row (with column names), check this box to skip it.",
        )

        tk.Label(self.root, text="URL Column Index (0-based):").grid(
            row=1, column=2, padx=5, pady=5, sticky="e"
        )
        self.csv_column_entry = tk.Entry(self.root, width=5)
        self.csv_column_entry.grid(row=1, column=3, padx=5, pady=5, sticky="w")
        self.csv_column_entry.insert(0, "0")
        col_help = tk.Label(self.root, text="?", fg="blue", cursor="question_arrow")
        col_help.grid(row=1, column=4, padx=5, pady=5, sticky="w")
        ToolTip(
            col_help,
            "The column index (starting at 0) that contains the website URL in your CSV file.",
        )

        # Row 2: wkhtmltopdf Path
        tk.Label(self.root, text="wkhtmltopdf Path:").grid(
            row=2, column=0, sticky="e", padx=5, pady=5
        )
        self.wk_entry = tk.Entry(self.root, width=50)
        self.wk_entry.grid(row=2, column=1, padx=5, pady=5)
        self.wk_entry.insert(0, discover_wkhtmltopdf())
        tk.Button(self.root, text="Browse", command=self.browse_wkhtmltopdf).grid(
            row=2, column=2, padx=5, pady=5
        )

        # Row 3: Output Mode Selection
        self.output_mode = tk.StringVar(master=self.root, value="merged")
        mode_frame = tk.Frame(self.root)
        mode_frame.grid(row=3, column=0, columnspan=5, pady=5)
        tk.Label(mode_frame, text="Output Mode:").pack(side=tk.LEFT)
        tk.Radiobutton(
            mode_frame,
            text="Merge all into one PDF",
            variable=self.output_mode,
            value="merged",
            command=self.toggle_output_options,
        ).pack(side=tk.LEFT, padx=5)
        tk.Radiobutton(
            mode_frame,
            text="Save each webpage separately",
            variable=self.output_mode,
            value="separate",
            command=self.toggle_output_options,
        ).pack(side=tk.LEFT, padx=5)

        # Row 4-5: Output Options (Merged vs. Separate)
        self.output_pdf_label = tk.Label(self.root, text="Output PDF:")
        self.output_pdf_label.grid(row=4, column=0, sticky="e", padx=5, pady=5)
        self.output_pdf_entry = tk.Entry(self.root, width=50)
        self.output_pdf_entry.grid(row=4, column=1, padx=5, pady=5)
        self.output_pdf_entry.insert(0, "merged_output.pdf")
        self.output_pdf_browse_button = tk.Button(
            self.root, text="Browse", command=self.browse_save_pdf
        )
        self.output_pdf_browse_button.grid(row=4, column=2, padx=5, pady=5)

        self.output_dir_label = tk.Label(self.root, text="Output Directory:")
        self.output_dir_entry = tk.Entry(self.root, width=50)
        self.output_dir_browse_button = tk.Button(
            self.root, text="Browse", command=self.browse_output_dir
        )
        self.naming_label = tk.Label(self.root, text="Naming Scheme:")
        self.naming_scheme = tk.StringVar(master=self.root, value="Sequential with Timestamp")
        self.naming_combo = ttk.Combobox(
            self.root,
            textvariable=self.naming_scheme,
            values=["Sequential with Timestamp", "Website Domain"],
            state="readonly",
        )
        self.naming_hint = tk.Label(
            self.root,
            text="(Website Domain: name PDFs after website domain; duplicates get index)",
        )
        self.output_dir_label.grid(row=4, column=0, sticky="e", padx=5, pady=5)
        self.output_dir_entry.grid(row=4, column=1, padx=5, pady=5)
        self.output_dir_browse_button.grid(row=4, column=2, padx=5, pady=5)
        self.naming_label.grid(row=5, column=0, sticky="e", padx=5, pady=5)
        self.naming_combo.grid(row=5, column=1, padx=5, pady=5, sticky="w")
        self.naming_hint.grid(row=5, column=2, columnspan=3, padx=5, pady=5, sticky="w")
        self.hide_separate_mode_widgets()

        # Row 6: Toggle Advanced Options Button
        self.toggle_adv_button = tk.Button(
            self.root, text="Hide Advanced Options", command=self.toggle_advanced
        )
        self.toggle_adv_button.grid(row=6, column=0, columnspan=5, pady=5)

        # Row 7: Advanced Options (wkhtmltopdf settings, Concurrency & Timeout)
        self.advanced_frame = tk.LabelFrame(self.root, text="Advanced Options")
        self.advanced_frame.grid(row=7, column=0, columnspan=5, padx=5, pady=5, sticky="ew")

        tk.Label(self.advanced_frame, text="Page Size:").grid(
            row=0, column=0, padx=5, pady=5, sticky="e"
        )
        self.page_size_var = tk.StringVar(master=self.root, value="A4")
        self.page_size_option = ttk.Combobox(
            self.advanced_frame,
            textvariable=self.page_size_var,
            values=list(DEFAULT_PAGE_SIZES),
            state="readonly",
        )
        self.page_size_option.grid(row=0, column=1, padx=5, pady=5, sticky="w")

        tk.Label(self.advanced_frame, text="Orientation:").grid(
            row=0, column=2, padx=5, pady=5, sticky="e"
        )
        self.orientation_var = tk.StringVar(master=self.root, value="Portrait")
        self.orientation_option = ttk.Combobox(
            self.advanced_frame,
            textvariable=self.orientation_var,
            values=list(DEFAULT_ORIENTATIONS),
            state="readonly",
        )
        self.orientation_option.grid(row=0, column=3, padx=5, pady=5, sticky="w")

        tk.Label(self.advanced_frame, text="Margin Top (mm):").grid(
            row=1, column=0, padx=5, pady=5, sticky="e"
        )
        self.margin_top_entry = tk.Entry(self.advanced_frame, width=10)
        self.margin_top_entry.grid(row=1, column=1, padx=5, pady=5, sticky="w")
        self.margin_top_entry.insert(0, "10")

        tk.Label(self.advanced_frame, text="Margin Bottom (mm):").grid(
            row=1, column=2, padx=5, pady=5, sticky="e"
        )
        self.margin_bottom_entry = tk.Entry(self.advanced_frame, width=10)
        self.margin_bottom_entry.grid(row=1, column=3, padx=5, pady=5, sticky="w")
        self.margin_bottom_entry.insert(0, "10")

        tk.Label(self.advanced_frame, text="Margin Left (mm):").grid(
            row=2, column=0, padx=5, pady=5, sticky="e"
        )
        self.margin_left_entry = tk.Entry(self.advanced_frame, width=10)
        self.margin_left_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")
        self.margin_left_entry.insert(0, "10")

        tk.Label(self.advanced_frame, text="Margin Right (mm):").grid(
            row=2, column=2, padx=5, pady=5, sticky="e"
        )
        self.margin_right_entry = tk.Entry(self.advanced_frame, width=10)
        self.margin_right_entry.grid(row=2, column=3, padx=5, pady=5, sticky="w")
        self.margin_right_entry.insert(0, "10")

        tk.Label(self.advanced_frame, text="Max Workers:").grid(
            row=3, column=0, padx=5, pady=5, sticky="e"
        )
        self.max_workers_spin = tk.Spinbox(
            self.advanced_frame, from_=MIN_MAX_WORKERS, to=MAX_MAX_WORKERS, width=5
        )
        self.max_workers_spin.grid(row=3, column=1, padx=5, pady=5, sticky="w")
        self.max_workers_spin.delete(0, tk.END)
        self.max_workers_spin.insert(0, str(DEFAULT_MAX_WORKERS))

        tk.Label(self.advanced_frame, text="Timeout (sec):").grid(
            row=3, column=2, padx=5, pady=5, sticky="e"
        )
        self.timeout_entry = tk.Entry(self.advanced_frame, width=8)
        self.timeout_entry.grid(row=3, column=3, padx=5, pady=5, sticky="w")
        self.timeout_entry.insert(0, str(DEFAULT_TIMEOUT_SECONDS))

        tk.Label(
            self.advanced_frame,
            text="(More workers = faster but more CPU intensive; timeout applies per webpage)",
        ).grid(row=4, column=0, columnspan=4, padx=5, pady=2, sticky="w")

        # Row 8-9: Progress Bar & ETA
        self.progress_bar = ttk.Progressbar(
            self.root, orient="horizontal", length=500, mode="determinate"
        )
        self.progress_bar.grid(row=8, column=0, columnspan=5, padx=5, pady=5)
        self.eta_label = tk.Label(self.root, text="Estimated Time Remaining: N/A")
        self.eta_label.grid(row=9, column=0, columnspan=5, padx=5, pady=5)

        # Row 10: Start & Cancel Buttons
        self.start_button = tk.Button(
            self.root, text="Start Conversion", command=self.start_conversion
        )
        self.start_button.grid(row=10, column=0, columnspan=3, pady=10)
        self.cancel_button = tk.Button(
            self.root, text="Cancel", command=self.cancel_conversion, state=tk.DISABLED
        )
        self.cancel_button.grid(row=10, column=3, columnspan=2, pady=10)

        # Row 11: Log Output Area
        self.text_box = tk.Text(self.root, width=80, height=15, state=tk.DISABLED)
        self.text_box.grid(row=11, column=0, columnspan=5, padx=5, pady=5)

    def toggle_advanced(self) -> None:
        if self.advanced_visible.get():
            self.advanced_frame.grid_remove()
            self.toggle_adv_button.config(text="Show Advanced Options")
            self.advanced_visible.set(False)
        else:
            self.advanced_frame.grid()
            self.toggle_adv_button.config(text="Hide Advanced Options")
            self.advanced_visible.set(True)

    # File Dialogs
    def browse_csv(self) -> None:
        filename = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv")])
        if filename:
            self.csv_entry.delete(0, tk.END)
            self.csv_entry.insert(0, filename)

    def browse_wkhtmltopdf(self) -> None:
        filetypes = [("Executable", "*.exe")] if os.name == "nt" else None
        filename = filedialog.askopenfilename(filetypes=filetypes)
        if filename:
            self.wk_entry.delete(0, tk.END)
            self.wk_entry.insert(0, filename)

    def browse_save_pdf(self) -> None:
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF Files", "*.pdf")],
            initialfile="merged_output.pdf",
        )
        if filename:
            self.output_pdf_entry.delete(0, tk.END)
            self.output_pdf_entry.insert(0, filename)

    def browse_output_dir(self) -> None:
        directory = filedialog.askdirectory()
        if directory:
            self.output_dir_entry.delete(0, tk.END)
            self.output_dir_entry.insert(0, directory)

    def hide_separate_mode_widgets(self) -> None:
        self.output_dir_label.grid_remove()
        self.output_dir_entry.grid_remove()
        self.output_dir_browse_button.grid_remove()
        self.naming_label.grid_remove()
        self.naming_combo.grid_remove()
        self.naming_hint.grid_remove()

    def show_separate_mode_widgets(self) -> None:
        self.output_dir_label.grid()
        self.output_dir_entry.grid()
        self.output_dir_browse_button.grid()
        self.naming_label.grid()
        self.naming_combo.grid()
        self.naming_hint.grid()

    def toggle_output_options(self) -> None:
        if self.output_mode.get() == "merged":
            self.output_pdf_label.grid()
            self.output_pdf_entry.grid()
            self.output_pdf_browse_button.grid()
            self.hide_separate_mode_widgets()
        else:
            self.output_pdf_label.grid_remove()
            self.output_pdf_entry.grid_remove()
            self.output_pdf_browse_button.grid_remove()
            self.show_separate_mode_widgets()

    # Thread-safe UI Queue & Logging
    def _post_ui(self, kind: str, payload: object) -> None:
        self._ui_queue.put((kind, payload))

    def _schedule_queue_drain(self) -> None:
        if not self._closing:
            self._drain_after_id = self.root.after(100, self._drain_ui_queue)

    def _drain_ui_queue(self) -> None:
        self._drain_after_id = None
        while True:
            try:
                kind, payload = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                self._handle_ui_event(kind, payload)
            except Exception as exc:
                self.logger.exception("Error handling UI event '%s'", kind)
                self._append_log_line(f"UI error: {exc}")
        self._schedule_queue_drain()

    def _handle_ui_event(self, kind: str, payload: object) -> None:
        if kind == "log":
            self._append_log_line(str(payload))
        elif kind == "progress":
            completed, total, elapsed = payload  # type: ignore[misc]
            self.progress_bar["maximum"] = max(total, 1)
            self.progress_bar["value"] = completed
            if completed <= 0:
                self.eta_label.config(text="Estimated Time Remaining: Calculating...")
            elif completed >= total:
                self.eta_label.config(text="Estimated Time Remaining: 0 sec")
            else:
                remaining = total - completed
                eta_seconds = remaining * (elapsed / completed)
                self.eta_label.config(
                    text=f"Estimated Time Remaining: {format_eta(eta_seconds)}"
                )
        elif kind == "status":
            self.eta_label.config(text=str(payload))
        elif kind == "done":
            title, message, level = payload  # type: ignore[misc]
            self._active_job = None
            self.start_button.config(state=tk.NORMAL)
            self.cancel_button.config(state=tk.DISABLED, text="Cancel")
            if self._closing:
                return
            if level == "error":
                messagebox.showerror(title, message)
            elif level == "warning":
                messagebox.showwarning(title, message)
            else:
                messagebox.showinfo(title, message)

    def _append_log_line(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        line = f"[{timestamp}] {message}"
        self.text_box.config(state=tk.NORMAL)
        self.text_box.insert(tk.END, line + "\n")
        self.text_box.config(state=tk.DISABLED)
        self.text_box.see(tk.END)

    def log(self, message: str, level: int = logging.INFO) -> None:
        safe_msg = sanitize_log_text(message, max_length=1000)
        self.logger.log(level, "%s", safe_msg)
        self._post_ui("log", safe_msg)

    def _set_running_state(self, running: bool) -> None:
        if running:
            self.start_button.config(state=tk.DISABLED)
            self.cancel_button.config(state=tk.NORMAL, text="Cancel")
        else:
            self.start_button.config(state=tk.NORMAL)
            self.cancel_button.config(state=tk.DISABLED, text="Cancel")

    # Conversion Lifecycle
    def start_conversion(self) -> None:
        if self._active_job is not None:
            messagebox.showwarning("Busy", "A conversion is already running.")
            return

        # Validate CSV path & column index.
        csv_file = self.csv_entry.get().strip()
        if not os.path.isfile(csv_file):
            messagebox.showerror("Error", "Please select a valid CSV file.")
            return
        try:
            col_index = validate_int_range(
                self.csv_column_entry.get(), "URL Column Index", 0, 10000
            )
        except ValueError as exc:
            messagebox.showerror("Error", str(exc))
            return

        # Validate wkhtmltopdf executable.
        wk_path = self.wk_entry.get().strip()
        ok_wk, wk_err = validate_wkhtmltopdf_path(wk_path)
        if not ok_wk:
            messagebox.showerror("Error", wk_err)
            return

        # Validate margins, max workers, and timeout.
        try:
            options: Dict[str, object] = {
                "page-size": self.page_size_var.get(),
                "orientation": self.orientation_var.get(),
                "margin-top": validate_margin(self.margin_top_entry.get(), "Margin Top"),
                "margin-bottom": validate_margin(
                    self.margin_bottom_entry.get(), "Margin Bottom"
                ),
                "margin-left": validate_margin(self.margin_left_entry.get(), "Margin Left"),
                "margin-right": validate_margin(
                    self.margin_right_entry.get(), "Margin Right"
                ),
            }
            max_workers = validate_int_range(
                self.max_workers_spin.get(),
                "Max Workers",
                MIN_MAX_WORKERS,
                MAX_MAX_WORKERS,
            )
            timeout = validate_int_range(
                self.timeout_entry.get(),
                "Timeout (sec)",
                MIN_TIMEOUT_SECONDS,
                MAX_TIMEOUT_SECONDS,
            )
        except ValueError as exc:
            messagebox.showerror("Error", str(exc))
            return

        # Validate & prepare output destination.
        mode = self.output_mode.get()
        ok_dest, resolved_dest, dest_err = validate_output_destination(
            mode, self.output_pdf_entry.get(), self.output_dir_entry.get()
        )
        if not ok_dest:
            messagebox.showerror("Error", dest_err)
            return

        if mode == "merged" and os.path.exists(resolved_dest):
            overwrite = messagebox.askyesno(
                "Overwrite File?",
                f"The file already exists:\n{resolved_dest}\n\nDo you want to overwrite it?",
            )
            if not overwrite:
                return

        # Clear previous log view and progress now that inputs are valid.
        self.text_box.config(state=tk.NORMAL)
        self.text_box.delete("1.0", tk.END)
        self.text_box.config(state=tk.DISABLED)
        self.progress_bar["value"] = 0
        self.eta_label.config(text="Estimated Time Remaining: Calculating...")

        # Launch background coordinator thread.
        job = ConversionJob(logger=self.logger)
        self._active_job = job
        self.start_time = time.time()
        self._set_running_state(True)

        params = {
            "csv_file": csv_file,
            "has_header": self.csv_header_var.get(),
            "col_index": col_index,
            "wk_path": wk_path,
            "options": options,
            "mode": mode,
            "destination": resolved_dest,
            "naming_scheme": self.naming_scheme.get(),
            "max_workers": max_workers,
            "timeout": timeout,
        }
        worker = threading.Thread(
            target=self._run_job, args=(job, params), daemon=True
        )
        self._worker_thread = worker
        worker.start()

    def _run_job(self, job: ConversionJob, params: Dict[str, object]) -> None:
        temp_folder: Optional[str] = None
        mode = str(params["mode"])
        destination = str(params["destination"])
        succeeded: List[UrlResult] = []
        failed: List[UrlResult] = []
        cancelled_count = 0

        try:
            # Step 1: Load and validate CSV off the UI thread.
            self._post_ui("status", "Reading CSV file...")
            try:
                csv_result = read_urls_from_csv(
                    str(params["csv_file"]),
                    has_header=bool(params["has_header"]),
                    column_index=int(params["col_index"]),  # type: ignore[arg-type]
                )
            except Exception as exc:
                self.log(f"Error reading CSV file: {exc}", level=logging.ERROR)
                self._post_ui("done", ("Error", f"Error reading CSV file:\n{exc}", "error"))
                return

            self.log(
                f"Loaded CSV using {csv_result.encoding_used}: "
                f"{len(csv_result.urls)} valid URL(s) "
                f"(skipped: {csv_result.skipped_blank} blank, "
                f"{csv_result.skipped_short} short row(s), "
                f"{csv_result.skipped_invalid} invalid, "
                f"{csv_result.skipped_duplicates} duplicate)."
            )
            for warning in csv_result.warnings:
                self.log(warning, level=logging.WARNING)

            if not csv_result.urls:
                self._post_ui("status", "Estimated Time Remaining: N/A")
                self._post_ui(
                    "done",
                    (
                        "No Valid URLs",
                        "No valid HTTP/HTTPS URLs were found in the CSV file.",
                        "info",
                    ),
                )
                return

            urls = csv_result.urls
            total_urls = len(urls)
            self._post_ui("progress", (0, total_urls, 0.0))

            # Step 2: Prepare unique output paths.
            if mode == "merged":
                temp_folder = tempfile.mkdtemp(prefix="webpage2pdf_")
                work_items: List[Tuple[int, str, str]] = [
                    (i, url, os.path.join(temp_folder, f"page_{i}.pdf"))
                    for i, url in enumerate(urls, start=1)
                ]
            else:
                used_paths: Set[str] = set()
                timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
                naming = str(params["naming_scheme"])
                work_items = []
                for i, url in enumerate(urls, start=1):
                    if naming == "Website Domain":
                        stem = domain_basename(url)
                    else:
                        stem = f"page_{i}_{timestamp}"
                    out_path = resolve_unique_path(
                        destination, stem, ext=".pdf", used_paths=used_paths
                    )
                    work_items.append((i, url, out_path))

            # Step 3: Convert URLs concurrently.
            start_ts = time.time()
            completed = 0
            wk_path = str(params["wk_path"])
            options = params["options"]  # type: ignore[assignment]
            max_workers = int(params["max_workers"])  # type: ignore[arg-type]
            timeout = int(params["timeout"])  # type: ignore[arg-type]

            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                future_map = {
                    executor.submit(
                        job.run_url, wk_path, url, idx, options, out_path, timeout
                    ): (idx, url)
                    for idx, url, out_path in work_items
                }
                for future in concurrent.futures.as_completed(future_map):
                    idx, url = future_map[future]
                    safe_url = sanitize_url_for_log(url)
                    try:
                        res = future.result()
                    except Exception as exc:
                        self.logger.exception("Worker crashed for URL %s", safe_url)
                        res = UrlResult(idx, url, "", False, str(exc))

                    completed += 1
                    elapsed = max(0.0, time.time() - start_ts)
                    self._post_ui("progress", (completed, total_urls, elapsed))

                    if res.cancelled:
                        cancelled_count += 1
                    elif res.success:
                        succeeded.append(res)
                        self.log(f"[{idx}/{total_urls}] Converted: {safe_url}")
                    else:
                        failed.append(res)
                        self.log(
                            f"[{idx}/{total_urls}] FAILED: {safe_url} - {res.error}",
                            level=logging.ERROR,
                        )

            # Step 4: Handle cancellation without claiming success.
            if job.cancel_event.is_set():
                self._post_ui("status", "Estimated Time Remaining: Cancelled")
                summary = (
                    f"Conversion cancelled.\n"
                    f"Succeeded: {len(succeeded)}, Failed: {len(failed)}, "
                    f"Cancelled/Skipped: {cancelled_count}"
                )
                self.log(summary.replace("\n", " "))
                self._post_ui("done", ("Cancelled", summary, "warning"))
                return

            # Step 5: Finalize output (merge or report separate files).
            if mode == "merged":
                if not succeeded:
                    msg = (
                        f"All {total_urls} URL(s) failed to convert. "
                        "No merged PDF was created."
                    )
                    self.log(msg, level=logging.ERROR)
                    self._post_ui("done", ("Conversion Failed", msg, "error"))
                    return

                self._post_ui("status", "Merging PDFs...")
                self.log(f"Merging {len(succeeded)} PDF file(s)...")
                entries = [(r.index, r.url, r.output_path) for r in succeeded]
                merge_result = merge_pdfs(
                    entries, destination, cancel_event=job.cancel_event
                )
                for m_idx, m_url, m_err in merge_result.failed_entries:
                    self.log(
                        f"Skipped during merge [#{m_idx}] {sanitize_url_for_log(m_url)}: {m_err}",
                        level=logging.ERROR,
                    )

                if merge_result.cancelled:
                    self._post_ui("status", "Estimated Time Remaining: Cancelled")
                    self.log("Merge cancelled by user.")
                    self._post_ui(
                        "done", ("Cancelled", "Conversion cancelled during merge.", "warning")
                    )
                    return

                if not merge_result.success:
                    err = merge_result.error or "Unknown merge error."
                    self.log(err, level=logging.ERROR)
                    self._post_ui("done", ("Error", err, "error"))
                    return

                merge_fail_count = len(merge_result.failed_entries)
                total_failed = len(failed) + merge_fail_count
                if total_failed > 0:
                    summary = (
                        f"Merged PDF created with {merge_result.merged_count} webpage(s) at:\n"
                        f"{merge_result.output_path}\n\n"
                        f"Failed/skipped: {total_failed} URL(s). See log for details."
                    )
                    self.log(summary.replace("\n", " "), level=logging.WARNING)
                    self._post_ui("done", ("Completed with Errors", summary, "warning"))
                else:
                    summary = (
                        f"Merged PDF created ({merge_result.merged_count} webpage(s)) at:\n"
                        f"{merge_result.output_path}"
                    )
                    self.log(summary.replace("\n", " "))
                    self._post_ui("done", ("Success", summary, "info"))
            else:
                if not succeeded:
                    msg = f"All {total_urls} URL(s) failed to convert. See log for details."
                    self.log(msg, level=logging.ERROR)
                    self._post_ui("done", ("Conversion Failed", msg, "error"))
                elif failed:
                    summary = (
                        f"Converted {len(succeeded)} webpage(s) to:\n{destination}\n\n"
                        f"Failed: {len(failed)} URL(s). See log for details."
                    )
                    self.log(summary.replace("\n", " "), level=logging.WARNING)
                    self._post_ui("done", ("Completed with Errors", summary, "warning"))
                else:
                    summary = (
                        f"Successfully converted {len(succeeded)} webpage(s) to:\n{destination}"
                    )
                    self.log(summary.replace("\n", " "))
                    self._post_ui("done", ("Success", summary, "info"))

        except Exception as exc:
            self.logger.exception("Unhandled error in conversion job")
            msg = f"Unexpected error: {sanitize_log_text(str(exc), 300)}"
            self._post_ui("log", msg)
            self._post_ui("done", ("Error", msg, "error"))
        finally:
            if temp_folder and os.path.isdir(temp_folder):
                shutil.rmtree(temp_folder, ignore_errors=True)

    def cancel_conversion(self) -> None:
        job = self._active_job
        if job is None:
            return
        self.cancel_button.config(state=tk.DISABLED, text="Cancelling...")
        self.log("Cancellation requested. Stopping active worker processes...")
        threading.Thread(target=job.cancel, daemon=True).start()

    def on_close(self) -> None:
        if self._active_job is not None:
            confirm = messagebox.askyesno(
                "Conversion in Progress",
                "A conversion is currently running. Cancel it and exit?",
            )
            if not confirm:
                return
            self._active_job.cancel()
            worker = self._worker_thread
            if worker is not None and worker.is_alive():
                worker.join(timeout=2.0)
        self._closing = True
        if self._drain_after_id is not None:
            try:
                self.root.after_cancel(self._drain_after_id)
            except tk.TclError:
                pass
            self._drain_after_id = None
        self.root.destroy()


# =============================================================================
# Main Entry Point
# =============================================================================
def main(argv: Optional[Sequence[str]] = None) -> int:
    try:
        rc = bootstrap_venv(argv=argv)
    except RuntimeError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    if rc is not None:
        return rc

    if tk is None:
        print(
            "Tkinter is not available in this Python installation.\n"
            "Install Python with Tcl/Tk support (on Debian/Ubuntu: sudo apt install python3-tk).",
            file=sys.stderr,
        )
        return 1

    configure_logging()
    root = tk.Tk()
    WebPage2PDFBundle(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
