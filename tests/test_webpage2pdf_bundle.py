import io
import logging
import math
import os
import subprocess
import sys
import tempfile
import threading
import unittest
from unittest import mock

# Ensure the repository root is importable regardless of test runner cwd.
REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

import webpage2pdf_bundle as app


def _write_fake_pdf(path: str, payload: bytes = b"%PDF-1.4 fake content\n%%EOF\n") -> None:
    with open(path, "wb") as fh:
        fh.write(payload)


class FakePopen:
    """Minimal Popen double for deterministic offline subprocess tests."""

    def __init__(
        self,
        returncode=0,
        stderr="",
        stdout="",
        timeout_on_communicate=False,
        on_communicate=None,
        create_file=None,
        pid=12345,
    ):
        self.returncode = None
        self._final_returncode = returncode
        self._stderr = stderr
        self._stdout = stdout
        self._timeout_on_communicate = timeout_on_communicate
        self._on_communicate = on_communicate
        self._create_file = create_file
        self.pid = pid
        self.terminated = False
        self.killed = False
        self.communicate_calls = 0

    def poll(self):
        return self.returncode

    def communicate(self, timeout=None):
        self.communicate_calls += 1
        if self._on_communicate is not None:
            self._on_communicate(self, timeout)
        if self._timeout_on_communicate and self.communicate_calls == 1:
            raise subprocess.TimeoutExpired(cmd="wkhtmltopdf", timeout=timeout or 1)
        if self._create_file is not None and not self.terminated and not self.killed:
            path, data = self._create_file
            with open(path, "wb") as fh:
                fh.write(data)
        self.returncode = self._final_returncode
        return self._stdout, self._stderr

    def terminate(self):
        self.terminated = True
        self.returncode = -15

    def kill(self):
        self.killed = True
        self.returncode = -9

    def wait(self, timeout=None):
        if self.returncode is None:
            self.returncode = self._final_returncode
        return self.returncode


class FakePdfMerger:
    """Minimal PdfWriter/PdfMerger double."""

    def __init__(self, fail_on_paths=None, fail_on_write=None, write_bytes=b"%PDF-1.4 merged\n%%EOF\n"):
        self.fail_on_paths = set(fail_on_paths or ())
        self.fail_on_write = fail_on_write
        self.write_bytes = write_bytes
        self.appended = []
        self.closed = False

    def append(self, path):
        if path in self.fail_on_paths:
            raise ValueError(f"Corrupt PDF: {path}")
        self.appended.append(path)

    def write(self, fh):
        if self.fail_on_write is not None:
            raise self.fail_on_write
        fh.write(self.write_bytes)

    def close(self):
        self.closed = True


class TestImportSafety(unittest.TestCase):
    def test_import_has_no_bootstrap_or_log_side_effects(self):
        with tempfile.TemporaryDirectory() as tmp:
            code = (
                f"import os, sys; sys.path.insert(0, {REPO_ROOT!r}); "
                "import webpage2pdf_bundle; "
                "assert not os.path.exists('venv'); "
                "assert not os.path.exists('conversion.log'); "
                "assert webpage2pdf_bundle.APP_VERSION == '2.2.0'"
            )
            res = subprocess.run(
                [sys.executable, "-c", code],
                cwd=tmp,
                capture_output=True,
                text=True,
                shell=False,
            )
            self.assertEqual(res.returncode, 0, msg=res.stderr or res.stdout)
        self.assertEqual(app.APP_VERSION, "2.2.0")


class TestUrlAndCsvHandling(unittest.TestCase):
    def test_validate_url_accepts_http_and_https(self):
        ok, url, reason = app.validate_url("  https://example.com/path?a=1&b=2  ")
        self.assertTrue(ok)
        self.assertEqual(url, "https://example.com/path?a=1&b=2")
        self.assertEqual(reason, "")

        ok2, url2, _ = app.validate_url("http://localhost:8080/test")
        self.assertTrue(ok2)
        self.assertEqual(url2, "http://localhost:8080/test")

    def test_validate_url_rejects_dangerous_and_malformed_values(self):
        bad_urls = [
            "",
            "   ",
            "--enable-local-file-access",
            "file:///etc/passwd",
            "javascript:alert(1)",
            "data:text/html,<h1>hi</h1>",
            "ftp://example.com/file",
            "example.com",
            "https://",
            "https:///missing-host",
            "https://example.com/has space",
            "https://example.com/\ninjected",
            "https://example.com:notaport/",
            "https://example.com:99999/",
        ]
        for bad in bad_urls:
            ok, _, reason = app.validate_url(bad)
            self.assertFalse(ok, f"Expected URL to be rejected: {bad!r}")
            self.assertTrue(reason)

    def test_read_csv_utf8_bom_blanks_short_invalid_and_duplicates(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "urls.csv")
            content = (
                "url,label\r\n"
                "https://example.com/one,first\r\n"
                "\r\n"
                "   ,blank cell\r\n"
                "https://example.com/one,duplicate\r\n"
                "https://example.com/two,second\r\n"
                "file:///etc/passwd,bad scheme\r\n"
                "--cookie,flag injection\r\n"
                "https://user:secret@example.com/auth?token=abc123&page=2,valid\r\n"
            )
            with open(csv_path, "wb") as fh:
                fh.write(content.encode("utf-8-sig"))

            res = app.read_urls_from_csv(csv_path, has_header=True, column_index=0)
            self.assertEqual(res.encoding_used, "utf-8-sig")
            self.assertEqual(
                res.urls,
                [
                    "https://example.com/one",
                    "https://example.com/two",
                    "https://user:secret@example.com/auth?token=abc123&page=2",
                ],
            )
            self.assertEqual(res.skipped_blank, 2)
            self.assertEqual(res.skipped_duplicates, 1)
            self.assertEqual(res.skipped_invalid, 2)
            self.assertEqual(res.skipped_short, 0)

    def test_read_csv_utf8_bom_without_header_strips_bom(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "bom.csv")
            with open(csv_path, "wb") as fh:
                fh.write("https://example.com/bom\n".encode("utf-8-sig"))
            res = app.read_urls_from_csv(csv_path, has_header=False, column_index=0)
            self.assertEqual(res.urls, ["https://example.com/bom"])

    def test_read_csv_cp1252_fallback_and_inconsistent_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "win1252.csv")
            content = "name,url\ncaf\xe9,https://example.com/cafe\nonly-one-col\n"
            with open(csv_path, "wb") as fh:
                fh.write(content.encode("cp1252"))
            res = app.read_urls_from_csv(csv_path, has_header=True, column_index=1)
            self.assertEqual(res.encoding_used, "cp1252")
            self.assertEqual(res.urls, ["https://example.com/cafe"])
            self.assertEqual(res.skipped_short, 1)

    def test_read_csv_quoted_embedded_newline_preserved(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "multiline.csv")
            content = (
                'title,url\n'
                '"Line 1\nLine 2",https://example.com/multiline\n'
            )
            with open(csv_path, "w", encoding="utf-8", newline="") as fh:
                fh.write(content)
            res = app.read_urls_from_csv(csv_path, has_header=True, column_index=1)
            self.assertEqual(res.urls, ["https://example.com/multiline"])
            self.assertEqual(res.skipped_short, 0)

    def test_read_csv_rejects_negative_column_index(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "a.csv")
            with open(csv_path, "w", encoding="utf-8") as fh:
                fh.write("https://example.com\n")
            with self.assertRaises(ValueError):
                app.read_urls_from_csv(csv_path, column_index=-1)

    def test_read_csv_rejects_nul_bytes(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "binary.csv")
            with open(csv_path, "wb") as fh:
                fh.write(b"https://example.com\x00bad")
            with self.assertRaises(ValueError) as ctx:
                app.read_urls_from_csv(csv_path)
            self.assertIn("NUL", str(ctx.exception))


class TestSanitizationAndFilenames(unittest.TestCase):
    def test_sanitize_url_for_log_redacts_secrets_and_control_chars(self):
        raw = "https://alice:hunter2@example.com/api?token=s3cr3t&api_key=k99&page=3\r\nFAKE"
        sanitized = app.sanitize_url_for_log(raw)
        self.assertNotIn("hunter2", sanitized)
        self.assertNotIn("s3cr3t", sanitized)
        self.assertNotIn("k99", sanitized)
        self.assertNotIn("\r", sanitized)
        self.assertNotIn("\n", sanitized)
        self.assertIn("***@example.com", sanitized)
        self.assertIn("page=3", sanitized)

    def test_sanitize_log_text_redacts_embedded_urls_and_truncates(self):
        raw = "Error loading https://bob:pw@example.com/?password=xyz\nmore text " + ("x" * 600)
        clean = app.sanitize_log_text(raw, max_length=120)
        self.assertNotIn("pw@", clean)
        self.assertNotIn("xyz", clean)
        self.assertNotIn("\n", clean)
        self.assertLessEqual(len(clean), 120)
        self.assertTrue(clean.endswith("..."))

    def test_domain_basename_and_filename_sanitization(self):
        self.assertEqual(app.domain_basename("https://www.Example.COM:8080/page"), "example.com")
        # Leading www. only: must not mangle 'mywww.example.com'
        self.assertEqual(app.domain_basename("https://mywww.example.com/"), "mywww.example.com")
        self.assertEqual(app.domain_basename("https://user:pass@sub.example.com:443/"), "sub.example.com")
        self.assertEqual(app.sanitize_filename('CON'), "_CON")
        self.assertEqual(app.sanitize_filename('com1.test'), "_com1.test")
        self.assertEqual(app.sanitize_filename('a<b>c:d"e/f\\g|h?i*j...  '), "a_b_c_d_e_f_g_h_i_j")
        self.assertEqual(app.sanitize_filename("...   "), "page")
        self.assertLessEqual(len(app.sanitize_filename("a" * 200, max_length=40)), 40)

    def test_resolve_unique_path_avoids_disk_and_batch_collisions(self):
        with tempfile.TemporaryDirectory() as tmp:
            existing = os.path.join(tmp, "example.com.pdf")
            _write_fake_pdf(existing)
            used = set()
            p1 = app.resolve_unique_path(tmp, "example.com", ".pdf", used_paths=used)
            p2 = app.resolve_unique_path(tmp, "example.com", ".pdf", used_paths=used)
            self.assertEqual(os.path.basename(p1), "example.com_2.pdf")
            self.assertEqual(os.path.basename(p2), "example.com_3.pdf")
            self.assertNotEqual(os.path.normcase(p1), os.path.normcase(p2))

            p3 = app.resolve_unique_path(tmp, "Example.COM", ".pdf", used_paths=used)
            if os.path.normcase("A") == os.path.normcase("a"):
                self.assertEqual(os.path.basename(p3), "Example.COM_4.pdf")
            else:
                self.assertEqual(os.path.basename(p3), "Example.COM.pdf")

    def test_validate_output_destination_rejects_invalid_and_unwritable(self):
        with tempfile.TemporaryDirectory() as tmp:
            ok, _, _ = app.validate_output_destination("merged", "", "")
            self.assertFalse(ok)

            ok, _, _ = app.validate_output_destination("merged", tmp, "")
            self.assertFalse(ok)

            file_path = os.path.join(tmp, "existing.txt")
            with open(file_path, "w", encoding="utf-8") as fh:
                fh.write("x")
            ok, _, _ = app.validate_output_destination("separate", "", file_path)
            self.assertFalse(ok)

            ok, _, _ = app.validate_output_destination("separate", "", "")
            self.assertFalse(ok)

            with mock.patch.object(
                app, "check_directory_writable", return_value=(False, "Permission denied")
            ):
                ok, _, err = app.validate_output_destination("separate", "", tmp)
                self.assertFalse(ok)
                self.assertIn("Permission denied", err)

    def test_validate_margin_and_int_range_and_eta(self):
        self.assertEqual(app.validate_margin("10.5", "Margin Top"), 10.5)
        for bad in ("abc", "-1", "nan", "inf", "250"):
            with self.assertRaises(ValueError):
                app.validate_margin(bad, "Margin Top")

        self.assertEqual(app.validate_int_range("3", "Max Workers", 1, 16), 3)
        for bad in ("0", "17", "2.5", "abc"):
            with self.assertRaises(ValueError):
                app.validate_int_range(bad, "Max Workers", 1, 16)

        self.assertEqual(app.format_eta(None), "Calculating...")
        self.assertEqual(app.format_eta(-5), "Calculating...")
        self.assertEqual(app.format_eta(math.nan), "Calculating...")
        self.assertEqual(app.format_eta(math.inf), "Calculating...")
        self.assertEqual(app.format_eta(12.4), "12 sec")
        self.assertEqual(app.format_eta(125), "2m 05s")
        self.assertEqual(app.format_eta(3665), "1h 01m 05s")


class TestWkhtmltopdfExecution(unittest.TestCase):
    def test_discover_wkhtmltopdf_prefers_path(self):
        with mock.patch("shutil.which", return_value=r"C:\Tools with spaces\wkhtmltopdf.exe"), \
             mock.patch("os.path.isfile", return_value=True):
            self.assertEqual(
                app.discover_wkhtmltopdf(), r"C:\Tools with spaces\wkhtmltopdf.exe"
            )

    def test_build_command_uses_safe_argv_and_mm_units(self):
        wk_path = r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe"
        out_path = r"C:\My Outputs\folder with spaces\page 1.pdf"
        url = "https://example.com/search?a=1&b=2;rm%20-rf"
        opts = {
            "page-size": "Letter",
            "orientation": "Landscape",
            "margin-top": 10.0,
            "margin-bottom": 12.5,
            "margin-left": 5.0,
            "margin-right": 0.0,
        }
        cmd = app.build_wkhtmltopdf_command(wk_path, url, out_path, opts)
        self.assertIsInstance(cmd, list)
        self.assertEqual(cmd[0], wk_path)
        self.assertIn("--disable-local-file-access", cmd)
        self.assertIn("--load-error-handling", cmd)
        self.assertIn("abort", cmd)
        self.assertIn("10mm", cmd)
        self.assertIn("12.5mm", cmd)
        self.assertIn("0mm", cmd)
        self.assertEqual(cmd[-2], url)
        self.assertEqual(cmd[-1], out_path)

        with self.assertRaises(ValueError):
            app.build_wkhtmltopdf_command(wk_path, "file:///etc/passwd", out_path, opts)

    def test_classify_wkhtmltopdf_error(self):
        self.assertIn("TLS/SSL", app.classify_wkhtmltopdf_error(1, "SSL handshake failed"))
        self.assertIn("Redirect", app.classify_wkhtmltopdf_error(1, "Too many redirects"))
        self.assertIn("404", app.classify_wkhtmltopdf_error(1, "Error: ContentNotFoundError"))
        self.assertIn("401", app.classify_wkhtmltopdf_error(1, "HTTP 401 AuthenticationRequiredError"))
        self.assertIn("403", app.classify_wkhtmltopdf_error(1, "HTTP 403 ContentAccessDenied"))
        self.assertIn("DNS", app.classify_wkhtmltopdf_error(1, "HostNotFoundError"))
        err = app.classify_wkhtmltopdf_error(1, "Error https://u:secret@example.com/?token=s3cr3tval")
        self.assertNotIn("secret", err)
        self.assertNotIn("s3cr3tval", err)
        self.assertIn("token=***", err)

    def test_conversion_job_success_failure_timeout_and_cancel(self):
        with tempfile.TemporaryDirectory() as tmp:
            opts = {
                "page-size": "A4",
                "orientation": "Portrait",
                "margin-top": 10.0,
                "margin-bottom": 10.0,
                "margin-left": 10.0,
                "margin-right": 10.0,
            }

            # 1. Success writes valid PDF.
            job = app.ConversionJob()
            out_ok = os.path.join(tmp, "ok.pdf")
            ok_proc = FakePopen(
                returncode=0,
                create_file=(out_ok, b"%PDF-1.4 valid\n%%EOF\n"),
            )
            res = job.run_url(
                "wkhtmltopdf",
                "https://example.com/ok",
                1,
                opts,
                out_ok,
                timeout=5,
                popen_factory=lambda cmd, **kw: ok_proc,
            )
            self.assertTrue(res.success)
            self.assertTrue(app.is_valid_pdf(out_ok))
            self.assertEqual(job.active_process_count(), 0)

            # 2. Exit 0 with invalid/empty file fails and removes junk file.
            out_bad = os.path.join(tmp, "bad.pdf")
            bad_proc = FakePopen(returncode=0, create_file=(out_bad, b"not a pdf"))
            res_bad = job.run_url(
                "wkhtmltopdf",
                "https://example.com/bad",
                2,
                opts,
                out_bad,
                timeout=5,
                popen_factory=lambda cmd, **kw: bad_proc,
            )
            self.assertFalse(res_bad.success)
            self.assertFalse(os.path.exists(out_bad))

            # 3. Timeout terminates process and removes partial output.
            out_to = os.path.join(tmp, "to.pdf")
            _write_fake_pdf(out_to)
            to_proc = FakePopen(timeout_on_communicate=True)
            res_to = job.run_url(
                "wkhtmltopdf",
                "https://example.com/slow",
                3,
                opts,
                out_to,
                timeout=2,
                popen_factory=lambda cmd, **kw: to_proc,
            )
            self.assertFalse(res_to.success)
            self.assertIn("Timed out", res_to.error)
            self.assertTrue(to_proc.terminated)
            self.assertFalse(os.path.exists(out_to))
            self.assertEqual(job.active_process_count(), 0)

            # 4. Cancel race: cancel triggered right as Popen returns.
            out_cancel = os.path.join(tmp, "cancel.pdf")
            cancel_proc = FakePopen(returncode=0)

            def popen_with_cancel(cmd, **kw):
                self.assertFalse(kw.get("shell"))
                job.cancel()
                return cancel_proc

            res_cancel = job.run_url(
                "wkhtmltopdf",
                "https://example.com/cancel",
                4,
                opts,
                out_cancel,
                timeout=5,
                popen_factory=popen_with_cancel,
            )
            self.assertTrue(res_cancel.cancelled)
            self.assertFalse(res_cancel.success)
            self.assertTrue(cancel_proc.terminated)
            self.assertEqual(job.active_process_count(), 0)

            # 5. Pre-cancelled job never invokes Popen.
            called = []
            res_pre = job.run_url(
                "wkhtmltopdf",
                "https://example.com/skip",
                5,
                opts,
                os.path.join(tmp, "skip.pdf"),
                timeout=5,
                popen_factory=lambda *a, **kw: called.append(a),
            )
            self.assertTrue(res_pre.cancelled)
            self.assertEqual(called, [])


class TestPdfMerging(unittest.TestCase):
    def test_merge_skips_corrupt_pdf_and_writes_atomically(self):
        with tempfile.TemporaryDirectory() as tmp:
            p1 = os.path.join(tmp, "1.pdf")
            p2 = os.path.join(tmp, "2.pdf")
            p3 = os.path.join(tmp, "3.pdf")
            _write_fake_pdf(p1)
            _write_fake_pdf(p2)
            _write_fake_pdf(p3)
            out_pdf = os.path.join(tmp, "merged.pdf")

            fake_merger = FakePdfMerger(fail_on_paths={p2})
            res = app.merge_pdfs(
                [(3, "https://c.test", p3), (1, "https://a.test", p1), (2, "https://b.test", p2)],
                out_pdf,
                merger_factory=lambda: fake_merger,
            )
            self.assertTrue(res.success)
            self.assertEqual(res.merged_count, 2)
            self.assertEqual(fake_merger.appended, [p1, p3])
            self.assertEqual(len(res.failed_entries), 1)
            self.assertTrue(fake_merger.closed)
            self.assertTrue(app.is_valid_pdf(out_pdf))

    def test_merge_write_failure_preserves_existing_target(self):
        with tempfile.TemporaryDirectory() as tmp:
            p1 = os.path.join(tmp, "1.pdf")
            _write_fake_pdf(p1)
            out_pdf = os.path.join(tmp, "existing.pdf")
            original = b"%PDF-1.4 original intact\n%%EOF\n"
            _write_fake_pdf(out_pdf, original)

            fake_merger = FakePdfMerger(fail_on_write=PermissionError("Disk full"))
            res = app.merge_pdfs(
                [(1, "https://a.test", p1)],
                out_pdf,
                merger_factory=lambda: fake_merger,
            )
            self.assertFalse(res.success)
            self.assertIn("Disk full", res.error)
            with open(out_pdf, "rb") as fh:
                self.assertEqual(fh.read(), original)
            # Ensure no stray temp merge file left behind
            leftovers = [n for n in os.listdir(tmp) if n.startswith(".merge_")]
            self.assertEqual(leftovers, [])

    def test_merge_zero_valid_pdfs_or_cancelled_leaves_target_untouched(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_pdf = os.path.join(tmp, "out.pdf")
            res = app.merge_pdfs(
                [(1, "https://a.test", os.path.join(tmp, "missing.pdf"))],
                out_pdf,
                merger_factory=lambda: FakePdfMerger(),
            )
            self.assertFalse(res.success)
            self.assertFalse(os.path.exists(out_pdf))

            p1 = os.path.join(tmp, "1.pdf")
            _write_fake_pdf(p1)
            ev = threading.Event()
            ev.set()
            res_c = app.merge_pdfs(
                [(1, "https://a.test", p1)],
                out_pdf,
                cancel_event=ev,
                merger_factory=lambda: FakePdfMerger(),
            )
            self.assertTrue(res_c.cancelled)
            self.assertFalse(os.path.exists(out_pdf))

    def test_merge_cancel_during_write_preserves_existing_target(self):
        with tempfile.TemporaryDirectory() as tmp:
            p1 = os.path.join(tmp, "1.pdf")
            _write_fake_pdf(p1)
            out_pdf = os.path.join(tmp, "existing.pdf")
            original = b"%PDF-1.4 original intact\n%%EOF\n"
            _write_fake_pdf(out_pdf, original)

            ev = threading.Event()

            class CancelDuringWriteMerger(FakePdfMerger):
                def write(self, fh):
                    super().write(fh)
                    ev.set()

            res = app.merge_pdfs(
                [(1, "https://a.test", p1)],
                out_pdf,
                cancel_event=ev,
                merger_factory=CancelDuringWriteMerger,
            )
            self.assertTrue(res.cancelled)
            self.assertFalse(res.success)
            with open(out_pdf, "rb") as fh:
                self.assertEqual(fh.read(), original)
            leftovers = [n for n in os.listdir(tmp) if n.startswith(".merge_")]
            self.assertEqual(leftovers, [])


class TestBootstrapAndLogging(unittest.TestCase):
    def test_check_python_version(self):
        with self.assertRaises(RuntimeError):
            app.check_python_version((3, 7, 9))
        app.check_python_version((3, 8, 0))
        app.check_python_version((3, 12, 10))

    def test_bootstrap_no_bootstrap_flag_skips_setup(self):
        with mock.patch("subprocess.run") as run_mock:
            rc = app.bootstrap_venv(argv=["--no-bootstrap"])
            self.assertIsNone(rc)
            run_mock.assert_not_called()

    def test_bootstrap_existing_venv_with_deps_skips_pip_and_forwards_exit_code(self):
        with tempfile.TemporaryDirectory() as tmp:
            venv_dir, py_exe, _ = app.get_venv_paths(tmp)
            os.makedirs(os.path.dirname(py_exe), exist_ok=True)
            with open(py_exe, "w", encoding="utf-8") as fh:
                fh.write("")

            calls = []

            def fake_run(cmd, **kw):
                calls.append((cmd, kw))
                if "-c" in cmd:
                    return subprocess.CompletedProcess(cmd, 0, "", "")
                return subprocess.CompletedProcess(cmd, 7, "", "")

            with mock.patch.object(app, "is_in_venv", return_value=False), \
                 mock.patch.dict(os.environ, {}, clear=False), \
                 mock.patch("subprocess.run", side_effect=fake_run):
                os.environ.pop(app.BOOTSTRAP_GUARD_ENV, None)
                rc = app.bootstrap_venv(
                    argv=["--example"],
                    base_dir=tmp,
                    script_path=os.path.join(tmp, "webpage2pdf_bundle.py"),
                )

            self.assertEqual(rc, 7)
            self.assertEqual(len(calls), 2)
            self.assertFalse(any("pip" in str(c[0]) for c in calls))
            relaunch_cmd, relaunch_kw = calls[1]
            self.assertEqual(relaunch_cmd[-1], "--example")
            self.assertEqual(relaunch_kw["env"][app.BOOTSTRAP_GUARD_ENV], "1")
            self.assertFalse(relaunch_kw["shell"])

    def test_bootstrap_broken_venv_reports_actionable_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            os.makedirs(os.path.join(tmp, "venv"), exist_ok=True)
            with mock.patch.object(app, "is_in_venv", return_value=False), \
                 mock.patch.dict(os.environ, {}, clear=False):
                os.environ.pop(app.BOOTSTRAP_GUARD_ENV, None)
                with self.assertRaises(RuntimeError) as ctx:
                    app.bootstrap_venv(argv=[], base_dir=tmp)
            self.assertIn("--no-bootstrap", str(ctx.exception))

    def test_configure_logging_utf8_and_idempotent(self):
        with tempfile.TemporaryDirectory() as tmp:
            log_path = os.path.join(tmp, "test.log")
            logger = logging.getLogger(app.LOGGER_NAME)
            old_handlers = list(logger.handlers)
            logger.handlers.clear()
            try:
                app.configure_logging(log_path)
                app.configure_logging(log_path)
                self.assertEqual(len(logger.handlers), 1)
                logger.info("UTF-8 test: caf\xe9 \u2713")
                for h in logger.handlers:
                    h.flush()
                with open(log_path, "r", encoding="utf-8") as fh:
                    text = fh.read()
                self.assertIn("caf\xe9", text)
            finally:
                for h in logger.handlers:
                    h.close()
                logger.handlers.clear()
                logger.handlers.extend(old_handlers)


class TestGuiHelpers(unittest.TestCase):
    @unittest.skipIf(app.tk is None, "tkinter not available")
    def test_ui_event_done_resets_buttons_and_reports_warning(self):
        fake_root = mock.MagicMock()
        fake_root.after.return_value = "after-1"
        with mock.patch.object(app.WebPage2PDFBundle, "setup_gui"), \
             mock.patch.object(app.tk, "BooleanVar"), \
             mock.patch.object(app.messagebox, "showwarning") as warn_mock:
            gui = app.WebPage2PDFBundle(fake_root)
            gui.start_button = mock.MagicMock()
            gui.cancel_button = mock.MagicMock()
            gui.progress_bar = {}
            gui.eta_label = mock.MagicMock()
            gui._active_job = app.ConversionJob()

            gui._handle_ui_event("done", ("Completed with Errors", "1 failed", "warning"))
            self.assertIsNone(gui._active_job)
            gui.start_button.config.assert_called_with(state=app.tk.NORMAL)
            gui.cancel_button.config.assert_called_with(state=app.tk.DISABLED, text="Cancel")
            warn_mock.assert_called_once_with("Completed with Errors", "1 failed")

    @unittest.skipIf(app.tk is None, "tkinter not available")
    def test_on_close_cancels_active_job(self):
        fake_root = mock.MagicMock()
        fake_root.after.return_value = "after-1"
        with mock.patch.object(app.WebPage2PDFBundle, "setup_gui"), \
             mock.patch.object(app.tk, "BooleanVar"), \
             mock.patch.object(app.messagebox, "askyesno", return_value=True):
            gui = app.WebPage2PDFBundle(fake_root)
            job = app.ConversionJob()
            fake_thread = mock.MagicMock()
            fake_thread.is_alive.return_value = True
            gui._active_job = job
            gui._worker_thread = fake_thread
            gui.on_close()
            self.assertTrue(job.cancel_event.is_set())
            fake_thread.join.assert_called_once_with(timeout=2.0)
            self.assertTrue(gui._closing)
            fake_root.destroy.assert_called_once()

    @unittest.skipIf(app.tk is None, "tkinter not available")
    def test_tooltip_handles_destroyed_widget_safely(self):
        widget = mock.MagicMock()
        widget.winfo_exists.return_value = False
        tip = app.ToolTip(widget, "hello")
        tip.schedule()
        tip.showtip()
        self.assertIsNone(tip.tipwindow)

    @unittest.skipIf(app.tk is None, "tkinter not available")
    def test_run_job_cancelled_does_not_report_success(self):
        fake_root = mock.MagicMock()
        fake_root.after.return_value = "after-1"
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "u.csv")
            with open(csv_path, "w", encoding="utf-8") as fh:
                fh.write("https://example.com/1\nhttps://example.com/2\n")
            out_pdf = os.path.join(tmp, "merged.pdf")

            with mock.patch.object(app.WebPage2PDFBundle, "setup_gui"), \
                 mock.patch.object(app.tk, "BooleanVar"):
                gui = app.WebPage2PDFBundle(fake_root)
                job = app.ConversionJob()
                job.cancel()
                params = {
                    "csv_file": csv_path,
                    "has_header": False,
                    "col_index": 0,
                    "wk_path": "wkhtmltopdf",
                    "options": {"page-size": "A4", "orientation": "Portrait",
                                "margin-top": 10.0, "margin-bottom": 10.0,
                                "margin-left": 10.0, "margin-right": 10.0},
                    "mode": "merged",
                    "destination": out_pdf,
                    "naming_scheme": "Sequential with Timestamp",
                    "max_workers": 2,
                    "timeout": 5,
                }
                gui._run_job(job, params)

            events = []
            while not gui._ui_queue.empty():
                events.append(gui._ui_queue.get_nowait())
            done_events = [p for k, p in events if k == "done"]
            self.assertEqual(len(done_events), 1)
            self.assertEqual(done_events[0][0], "Cancelled")
            self.assertEqual(done_events[0][2], "warning")
            self.assertFalse(os.path.exists(out_pdf))

    @unittest.skipIf(app.tk is None, "tkinter not available")
    def test_run_job_partial_failure_merges_valid_and_warns(self):
        fake_root = mock.MagicMock()
        fake_root.after.return_value = "after-1"
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "u.csv")
            with open(csv_path, "w", encoding="utf-8") as fh:
                fh.write("https://example.com/ok\nhttps://example.com/fail\n")
            out_pdf = os.path.join(tmp, "merged.pdf")

            def fake_run_url(self_job, wk_path, url, index, options, output_path, timeout):
                if "ok" in url:
                    _write_fake_pdf(output_path)
                    return app.UrlResult(index, url, output_path, True)
                return app.UrlResult(index, url, output_path, False, "HTTP 404")

            with mock.patch.object(app.WebPage2PDFBundle, "setup_gui"), \
                 mock.patch.object(app.tk, "BooleanVar"), \
                 mock.patch.object(app.ConversionJob, "run_url", fake_run_url), \
                 mock.patch.object(app, "_create_pdf_merger", return_value=FakePdfMerger()):
                gui = app.WebPage2PDFBundle(fake_root)
                job = app.ConversionJob()
                params = {
                    "csv_file": csv_path,
                    "has_header": False,
                    "col_index": 0,
                    "wk_path": "wkhtmltopdf",
                    "options": {"page-size": "A4", "orientation": "Portrait",
                                "margin-top": 10.0, "margin-bottom": 10.0,
                                "margin-left": 10.0, "margin-right": 10.0},
                    "mode": "merged",
                    "destination": out_pdf,
                    "naming_scheme": "Sequential with Timestamp",
                    "max_workers": 2,
                    "timeout": 5,
                }
                gui._run_job(job, params)

            events = []
            while not gui._ui_queue.empty():
                events.append(gui._ui_queue.get_nowait())
            done_events = [p for k, p in events if k == "done"]
            self.assertEqual(len(done_events), 1)
            self.assertEqual(done_events[0][0], "Completed with Errors")
            self.assertEqual(done_events[0][2], "warning")
            self.assertTrue(app.is_valid_pdf(out_pdf))


if __name__ == "__main__":
    unittest.main()
