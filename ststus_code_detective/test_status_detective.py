import csv
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch
from urllib.error import URLError

from docx import Document

import status_detective as detective


class StatusDetectiveTests(unittest.TestCase):
    def test_invalid_urls_never_reach_the_transport(self) -> None:
        urls = ("data:,demo", "https:///posts", "http://example.test:65536")
        with patch.object(detective, "urlopen") as transport:
            for url in urls:
                with (
                    self.subTest(url=url),
                    redirect_stdout(io.StringIO()) as out,
                ):
                    self.assertEqual(detective.main(["GET", url]), 2)
                    self.assertIn("Status: none (Invalid URL)", out.getvalue())
            transport.assert_not_called()

    def test_ascii_only_console_can_print_a_unicode_argument(self) -> None:
        result = subprocess.run(
            [
                sys.executable,
                "-B",
                str(Path(detective.__file__)),
                "GET",
                "data:,caf\u00e9",
            ],
            env={**os.environ, "PYTHONIOENCODING": "ascii:strict"},
            capture_output=True,
            check=False,
            timeout=10,
        )
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn(b"Invalid URL", result.stdout)
        self.assertEqual(result.stderr, b"")

    def test_status_report_formats_any_url_and_method(self) -> None:
        url = "https://example.test/api/items?id=7"
        payload: dict[str, object] = {"name": "demo"}
        with patch.object(detective, "send", return_value=405) as send:
            report = detective.status_report("put", url, payload)
        send.assert_called_once_with("PUT", url, payload)
        self.assertEqual(
            report,
            f"PUT {url}\n  Status: 405 (Client Error)\n  Description: "
            "Method not allowed — this URI does not accept that method",
        )

    def test_status_report_rejects_a_payload_that_is_not_json(self) -> None:
        url = detective.BASE_URL + "/posts"
        with patch.object(detective, "urlopen") as transport:
            report = detective.status_report("POST", url, {"at": object()})
        transport.assert_not_called()
        self.assertIn("Status: none (Invalid Payload)", report)


class ReportTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        script = Path(directory.name) / "status_detective.py"
        self.enterContext(patch.object(detective, "__file__", str(script)))
        self.open_file = self.enterContext(
            patch.object(detective, "open_report")
        )
        self.output = self.enterContext(redirect_stdout(io.StringIO()))
        self.errors = self.enterContext(redirect_stderr(io.StringIO()))

    def saved_reports(self) -> tuple[list[dict[str, str]], str]:
        csv_path, docx_path = (
            call.args[0] for call in self.open_file.call_args_list
        )
        self.assertEqual(csv_path.with_suffix(".docx"), docx_path)
        with csv_path.open(encoding="utf-8-sig", newline="") as file:
            rows = list(csv.DictReader(file))
        document = Document(str(docx_path))
        text = [p.text for p in document.paragraphs]
        for table in document.tables:
            text += [cell.text for row in table.rows for cell in row.cells]
        return rows, "\n".join(text)

    def test_missing_response_does_not_skip_later_checks(self) -> None:
        outcomes = [URLError("offline"), 404, 201, 200, 404, 200]
        with patch.object(detective, "send", side_effect=outcomes):
            self.assertEqual(detective.main([]), 1)
        text = self.output.getvalue()
        self.assertEqual(text.count("  Status:"), 6)
        self.assertIn("GET /users/1/todos\n  Status: 200 (Success)", text)
        rows, word = self.saved_reports()
        self.assertEqual(
            [(r["Method"], r["Path"]) for r in rows],
            [(method, path) for method, path, _ in detective.CHECKS],
        )
        self.assertEqual(
            [r["Status"] for r in rows], ["", "404", "201", "200", "404", "200"]
        )
        self.assertEqual(rows[0]["Category"], "Network Error")
        self.assertIn("offline", rows[0]["Description"])
        self.assertIn("No HTTP response arrived", rows[0]["Explanation"])
        self.assertEqual(rows[1]["Reason"], "Not Found")
        self.assertEqual(
            json.loads(rows[2]["Request body"]), detective.CHECKS[2][2]
        )
        for r in rows:
            for value in (r["URL"], r["Category"], r["Description"]):
                self.assertIn(value, word)

    def test_failed_csv_open_still_opens_word_report(self) -> None:
        self.open_file.side_effect = [OSError("no app for .csv"), None]
        with patch.object(detective, "send", return_value=200):
            self.assertEqual(detective.main([]), 1)
        rows, _ = self.saved_reports()
        self.assertEqual(len(rows), 6)
        self.assertIn("no app for .csv", self.errors.getvalue())

    def test_cancelled_run_saves_the_results_so_far(self) -> None:
        with patch.object(
            detective, "send", side_effect=[200, KeyboardInterrupt]
        ):
            self.assertEqual(detective.main([]), 130)
        rows, _ = self.saved_reports()
        self.assertEqual([r["Path"] for r in rows], ["/posts/1"])

    def test_investigate_url_saves_separate_explained_reports(self) -> None:
        invalid = detective.investigate_url("GET", "ftp://example.test/")
        self.assertIn("Invalid URL", invalid)
        self.open_file.assert_not_called()

        url = "https://example.test/health"
        with patch.object(detective, "send", return_value=503):
            report = detective.investigate_url("get", url)
        self.assertTrue(report.startswith(f"GET {url}\n  Status: 503"))
        csv_path = self.open_file.call_args_list[0].args[0]
        self.assertTrue(csv_path.name.startswith("url_report_"))
        rows, word = self.saved_reports()
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["Reason"], "Service Unavailable")
        self.assertIn("5xx", rows[0]["Explanation"])
        self.assertIn("URL Status Report", word)
        self.assertIn(rows[0]["Explanation"], word)
