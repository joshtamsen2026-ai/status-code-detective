"""Status Code Detective: probe JSONPlaceholder and report on each response.

Run the six built-in checks: python status_detective.py
  The results are also saved beside this script as CSV and Word reports,
  which then open. The Word report needs: python -m pip install python-docx
Investigate any URL: python status_detective.py METHOD URL
  This prints the report, then saves and opens separate url_report files.
Report on any URL from Python: status_report("GET", "https://example.com/")
Also save and open url_report files: investigate_url("GET", "https://...")
An HTTP error status is a result; a request with no response is a failure.
"""

import csv
import json
import os
import re
import subprocess
import sys
from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from http.client import HTTPException, InvalidURL, responses
from io import TextIOWrapper
from pathlib import Path
from typing import TYPE_CHECKING
from urllib.error import HTTPError
from urllib.parse import urlsplit
from urllib.request import Request, urlopen

if TYPE_CHECKING:
    # Imported only for type hints; python-docx loads when a report is saved.
    from docx.document import Document as WordDocument

BASE_URL = "https://jsonplaceholder.typicode.com"
TIMEOUT_SECONDS = 10

# (method, path, JSON body or None)
CHECKS: list[tuple[str, str, dict[str, object] | None]] = [
    ("GET", "/posts/1", None),
    ("GET", "/posts/99999", None),
    (
        "POST",
        "/posts",
        {"title": "Detective notes", "body": "Case opened", "userId": 1},
    ),
    ("DELETE", "/posts/1", None),
    ("GET", "/invalidendpoint", None),
    ("GET", "/users/1/todos", None),
]

# What a 200/201 means for each method.
SUCCESS_OUTCOMES = {
    "GET": "resource returned",
    "POST": "resource created",
    "PUT": "resource replaced",
    "PATCH": "resource updated",
    "DELETE": "resource deleted",
}

DESCRIPTIONS = {
    204: "Request succeeded — no content returned",
    301: "Moved permanently — the resource has a new URI",
    304: "Not modified — your cached copy is still valid",
    400: "Bad request — the server could not understand the request",
    401: "Unauthorized — authentication is required",
    403: "Forbidden — you are not allowed to access this resource",
    404: "Not found — nothing exists at this URI",
    405: "Method not allowed — this URI does not accept that method",
    409: "Conflict — the request clashes with the resource's current state",
    422: "Unprocessable — the data was understood but failed validation",
    429: "Too many requests — slow down and retry later",
    500: "Internal server error — the server could not handle the request",
    502: "Bad gateway — an upstream server sent an invalid response",
    503: "Service unavailable — the server is down or overloaded",
    504: "Gateway timeout — an upstream server did not answer in time",
}

# What each kind of result means, for the saved reports.
EXPLANATIONS = {
    "Informational": (
        "1xx codes are interim replies: the server received the request "
        "and the client should continue."
    ),
    "Success": (
        "2xx codes mean the server received, understood, and accepted "
        "the request."
    ),
    "Redirection": (
        "3xx codes mean more action is needed, usually requesting the "
        "resource again at another URI."
    ),
    "Client Error": (
        "4xx codes mean the request itself has a problem, such as a wrong "
        "URI or method, bad data, or missing credentials. Change the "
        "request before trying again."
    ),
    "Server Error": (
        "5xx codes mean the server failed to handle a request that may be "
        "valid. Trying again later may succeed."
    ),
    "Unknown": (
        "This code is outside the standard 1xx-5xx classes, so its meaning "
        "is defined by the server."
    ),
    "Network Error": (
        "No HTTP response arrived, so there is no status code. The host "
        "may be unreachable, the connection may have timed out, or the "
        "network may be offline."
    ),
    "Invalid URL": (
        "The request was not sent because the URL is not a usable HTTP or "
        "HTTPS address."
    ),
    "Invalid Method": (
        "The request was not sent because the method is not a valid HTTP "
        "method name."
    ),
    "Invalid Payload": (
        "The request was not sent because its body could not be converted "
        "to JSON."
    ),
}


@dataclass(frozen=True)
class ProbeResult:
    """One request and what came back from it."""

    method: str
    url: str
    target: str
    status: int | None
    category: str
    description: str
    request_body: str
    exit_code: int

    @property
    def status_line(self) -> str:
        code = "none" if self.status is None else str(self.status)
        return f"{code} ({self.category})"

    @property
    def reason(self) -> str:
        """The standard reason phrase, such as "Not Found"."""
        return "" if self.status is None else responses.get(self.status, "")

    @property
    def explanation(self) -> str:
        return EXPLANATIONS.get(self.category, "")

    @property
    def details(self) -> list[tuple[str, str]]:
        """Labelled lines that document this result in the Word report."""
        if self.status is None:
            status = "No HTTP response"
        else:
            status = f"{self.status} {self.reason}".rstrip()
        lines = [
            ("Status", f"{status} ({self.category})"),
            ("Result", self.description),
            ("Explanation", self.explanation),
        ]
        if self.request_body:
            lines.append(("Request body", self.request_body))
        return lines

    @property
    def report(self) -> str:
        return (
            f"{self.method} {self.target}\n  Status: {self.status_line}\n"
            f"  Description: {self.description}"
        )


def categorize(status: int) -> str:
    """Name the class of an HTTP status code from its first digit."""
    categories = {
        1: "Informational",
        2: "Success",
        3: "Redirection",
        4: "Client Error",
        5: "Server Error",
    }
    return categories.get(status // 100, "Unknown")


def describe(method: str, status: int) -> str:
    """Explain a status code in plain words, using the method for successes."""
    if status in (200, 201):
        outcome = SUCCESS_OUTCOMES.get(method, "response returned")
        return f"Request succeeded — {outcome}"
    if status in DESCRIPTIONS:
        return DESCRIPTIONS[status]
    return responses.get(status, "Unrecognized status code")


def send(
    method: str, url: str, payload: dict[str, object] | None = None
) -> int:
    """Make the request and return its status code, error codes included."""
    parts = urlsplit(url)
    if parts.scheme not in ("http", "https") or not parts.hostname:
        raise ValueError("Expected an HTTP or HTTPS URL with a host.")
    # Accessing port validates its format and range before connecting.
    _ = parts.port
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    headers = (
        {"Content-Type": "application/json; charset=UTF-8"} if data else {}
    )
    request = Request(url, data=data, headers=headers, method=method)
    try:
        with urlopen(request, timeout=TIMEOUT_SECONDS) as response:
            status = response.status
            if not isinstance(status, int):
                raise HTTPException("The response had no HTTP status code.")
            return status
    except HTTPError as error:  # 4xx and 5xx arrive as exceptions in urllib
        error.close()
        return error.code


def _probe(
    method: str, url: str, payload: dict[str, object] | None = None
) -> ProbeResult:
    method = method.upper()
    target = url
    if url == BASE_URL or url.startswith(BASE_URL + "/"):
        target = url.removeprefix(BASE_URL) or "/"

    def result(
        status: int | None,
        category: str,
        description: str,
        exit_code: int,
        body: str = "",
    ) -> ProbeResult:
        return ProbeResult(
            method, url, target, status, category, description, body, exit_code
        )

    if not re.fullmatch(r"[A-Z0-9!#$%&'*+.^_`|~-]+", method):
        return result(None, "Invalid Method", "Expected an HTTP method.", 2)
    try:
        body = "" if payload is None else json.dumps(payload)
    except (TypeError, ValueError) as error:
        return result(None, "Invalid Payload", f"Not JSON — {error}", 2)
    try:
        status = send(method, url, payload)
    except (ValueError, InvalidURL) as error:
        return result(None, "Invalid URL", str(error), 2, body)
    except (OSError, HTTPException) as error:
        reason = getattr(error, "reason", error)
        return result(
            None, "Network Error", f"No response — {reason}", 1, body
        )
    return result(
        status, categorize(status), describe(method, status), 0, body
    )


def status_report(
    method: str, url: str, payload: dict[str, object] | None = None
) -> str:
    """Request any HTTP(S) URL with any method and return a status report.

    The report shows the method, the URL, the status code with its class,
    and a plain-language description. An optional payload is sent as JSON.
    Error statuses, invalid input, and network failures are described in
    the report instead of being raised.
    """
    return _probe(method, url, payload).report


def _csv_cell(value: object) -> object:
    # Stop spreadsheet apps from treating text as a formula.
    if isinstance(value, str) and value.lstrip().startswith(
        ("=", "+", "-", "@")
    ):
        return "'" + value
    return value


def write_csv(path: Path, results: list[ProbeResult]) -> None:
    """Write one row per request, with every detail of its result."""
    with path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow(
            (
                "Check",
                "Method",
                "Path",
                "URL",
                "Status",
                "Reason",
                "Category",
                "Description",
                "Explanation",
                "Request body",
            )
        )
        for number, r in enumerate(results, 1):
            row = (
                number,
                r.method,
                r.target,
                r.url,
                "" if r.status is None else r.status,
                r.reason,
                r.category,
                r.description,
                r.explanation,
                r.request_body,
            )
            writer.writerow(_csv_cell(cell) for cell in row)


def _word_text(text: str) -> str:
    """Show characters that Word XML forbids as escape sequences."""
    return re.sub(
        r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]",
        lambda m: ascii(m[0])[1:-1],
        text,
    )


def write_docx(
    path: Path,
    results: list[ProbeResult],
    title: str = "Status Code Detective Results",
) -> None:
    """Write a Word report: summary, results table, and explanations."""
    from docx import Document

    document = Document()
    document.add_heading(title, 0)
    document.add_paragraph(f"Generated {datetime.now():%Y-%m-%d %H:%M:%S}")
    counts = Counter(r.category for r in results)
    summary = ", ".join(f"{n} {category}" for category, n in counts.items())
    noun = "request" if len(results) == 1 else "requests"
    document.add_paragraph(f"{len(results)} {noun}: {summary}")
    _add_results_table(document, results)
    _add_explanations(document, results)
    document.save(str(path))


def _add_results_table(
    document: "WordDocument", results: list[ProbeResult]
) -> None:
    from docx.shared import Inches

    headers = ("#", "Request", "Status", "Description")
    widths = (Inches(0.4), Inches(1.8), Inches(1.4), Inches(2.4))
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.autofit = False
    for cell, header in zip(table.rows[0].cells, headers):
        cell.paragraphs[0].add_run(header).bold = True
    for number, r in enumerate(results, 1):
        values = (
            str(number),
            f"{r.method} {r.target}",
            r.status_line,
            r.description,
        )
        for cell, value in zip(table.add_row().cells, values):
            cell.text = _word_text(value)
    # LibreOffice reads the column widths, Word reads the cell widths.
    for column, width in zip(table.columns, widths):
        column.width = width
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = width


def _add_explanations(
    document: "WordDocument", results: list[ProbeResult]
) -> None:
    document.add_heading("Request details and explanations", level=1)
    for number, r in enumerate(results, 1):
        heading = f"{number}. {r.method} {r.url}"
        document.add_heading(_word_text(heading), level=2)
        for label, text in r.details:
            paragraph = document.add_paragraph()
            paragraph.add_run(f"{label}: ").bold = True
            paragraph.add_run(_word_text(text))


def open_report(path: Path) -> None:
    """Open a file with the default app for its type."""
    if sys.platform == "win32":
        os.startfile(path)
    else:
        opener = "open" if sys.platform == "darwin" else "xdg-open"
        subprocess.run([opener, str(path)], check=True)


def save_reports(
    results: list[ProbeResult],
    name: str = "status_results",
    title: str = "Status Code Detective Results",
) -> bool:
    """Save the results beside this script as CSV and Word files, open both.

    The files are named after `name` plus a timestamp; `title` heads the
    Word report. Returns False if either file could not be written or opened.
    """
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    base = Path(__file__).resolve().with_name(f"{name}_{stamp}")
    success = True
    for suffix in (".csv", ".docx"):
        path = base.with_suffix(suffix)
        try:
            if suffix == ".csv":
                write_csv(path, results)
            else:
                write_docx(path, results, title)
        except ImportError as error:
            print(
                f"Cannot write {path}: {error}. "
                "Run: python -m pip install python-docx",
                file=sys.stderr,
            )
            success = False
            continue
        except (OSError, ValueError) as error:
            print(f"Cannot write {path}: {error}", file=sys.stderr)
            success = False
            continue
        print(f"Saved: {path}")
        try:
            open_report(path)
        except (OSError, subprocess.CalledProcessError) as error:
            print(f"Saved but could not open {path}: {error}", file=sys.stderr)
            success = False
    return success


def _save_url_report(result: ProbeResult) -> bool:
    # Invalid input means no request was sent, so there is nothing to save.
    if result.exit_code == 2:
        return True
    return save_reports([result], "url_report", "URL Status Report")


def investigate_url(
    method: str, url: str, payload: dict[str, object] | None = None
) -> str:
    """Request any URL with any method, document it, and return the report.

    Works like status_report, but also saves the result beside this script
    as separate url_report CSV and Word files that explain what the status
    means, and opens both. Nothing is saved for invalid input, because no
    request is sent.
    """
    result = _probe(method, url, payload)
    _save_url_report(result)
    return result.report


def main(argv: list[str]) -> int:
    if len(argv) == 2:
        result = _probe(argv[0], argv[1])
        print(result.report)
        if not _save_url_report(result):
            return max(result.exit_code, 1)
        return result.exit_code
    if argv:
        print("usage: status_detective.py [METHOD URL]", file=sys.stderr)
        return 2
    results: list[ProbeResult] = []
    exit_code = 0
    try:
        for method, path, payload in CHECKS:
            result = _probe(method, BASE_URL + path, payload)
            results.append(result)
            print(result.report)
            print()
            exit_code = max(exit_code, result.exit_code)
    except KeyboardInterrupt:
        print("Cancelled by user.", file=sys.stderr)
        exit_code = 130
    if results and not save_reports(results):
        exit_code = max(exit_code, 1)
    return exit_code


if __name__ == "__main__":
    try:
        if isinstance(sys.stdout, TextIOWrapper):
            sys.stdout.reconfigure(errors="backslashreplace")
        sys.exit(main(sys.argv[1:]))
    except KeyboardInterrupt:
        print("Cancelled by user.", file=sys.stderr)
        sys.exit(130)
