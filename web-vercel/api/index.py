from __future__ import annotations

import base64
from http.server import BaseHTTPRequestHandler
import json
import os
import re
import sys
from urllib.parse import parse_qs, urlparse

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from profiler_core import (  # noqa: E402
    build_report_payload,
    group_rows_by_code,
    load_tabular_file,
    parse_tabular_bytes,
)
from report_pdf import render_360_report_pdf_bytes  # noqa: E402

SAMPLE_FILE = (
    os.path.join(ROOT_DIR, "Raw Data sample.xlsx")
    if os.path.exists(os.path.join(ROOT_DIR, "Raw Data sample.xlsx"))
    else os.path.join(ROOT_DIR, "sample_data.csv")
)
INDEX_HTML = os.path.join(ROOT_DIR, "public", "index.html")


def _build_response_payload(filename: str, headers: list[str], rows: list[list[str]]) -> dict:
    grouped, sorted_codes = group_rows_by_code(rows)
    users = []
    for code in sorted_codes:
        user_rows = grouped[code]
        comp_stats, rater_avgs = build_report_payload(headers, user_rows)
        users.append(
            {
                "code": code,
                "row_count": len(user_rows),
                "comp_stats": comp_stats,
                "rater_avgs": [[name, val] for name, val in rater_avgs],
                "rows": user_rows,
            }
        )
    return {
        "filename": filename,
        "headers": headers,
        "total_rows": len(rows),
        "users": users,
    }


class handler(BaseHTTPRequestHandler):
    def _send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, status: int, html_bytes: bytes) -> None:
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(html_bytes)))
        self.end_headers()
        self.wfile.write(html_bytes)

    def do_GET(self) -> None:
        try:
            parsed = urlparse(self.path)
            query = parse_qs(parsed.query)
            path = query.get("__route", [parsed.path])[0].rstrip("/") or "/"

            if path == "/api/analyze":
                if query.get("sample", [""])[0] == "1":
                    if not os.path.exists(SAMPLE_FILE):
                        self._send_json(404, {"error": "Sample dataset not found on server."})
                        return
                    headers, rows = load_tabular_file(SAMPLE_FILE)
                    self._send_json(
                        200, _build_response_payload("Raw Data sample.xlsx", headers, rows)
                    )
                    return

                self._send_json(
                    200,
                    {"status": "ok", "sample_available": os.path.exists(SAMPLE_FILE)},
                )
                return

            if path in ("/", "/index.html") and os.path.exists(INDEX_HTML):
                with open(INDEX_HTML, "rb") as f:
                    self._send_html(200, f.read())
                return

            self._send_json(404, {"error": f"Not found: {path}"})
        except Exception as exc:
            self._send_json(500, {"error": str(exc)})

    def do_POST(self) -> None:
        try:
            parsed = urlparse(self.path)
            query = parse_qs(parsed.query)
            path = query.get("__route", [parsed.path])[0].rstrip("/")
            length = int(self.headers.get("Content-Length", "0"))
            if length <= 0:
                self._send_json(400, {"error": "Empty request body."})
                return

            data = json.loads(self.rfile.read(length).decode("utf-8"))

            if path == "/api/analyze":
                filename = (data.get("filename") or "upload.xlsx").strip()
                content_b64 = data.get("content_base64") or ""
                if not content_b64:
                    self._send_json(400, {"error": "Missing file content."})
                    return
                headers, rows = parse_tabular_bytes(filename, base64.b64decode(content_b64))
                self._send_json(200, _build_response_payload(filename, headers, rows))
                return

            if path == "/api/report":
                user_code = str(data.get("user_code") or "").strip()
                if not user_code:
                    self._send_json(400, {"error": "Missing user_code."})
                    return

                if data.get("sample"):
                    if not os.path.exists(SAMPLE_FILE):
                        self._send_json(404, {"error": "Sample dataset not found on server."})
                        return
                    headers, rows = load_tabular_file(SAMPLE_FILE)
                else:
                    filename = (data.get("filename") or "upload.xlsx").strip()
                    content_b64 = data.get("content_base64") or ""
                    if not content_b64:
                        self._send_json(400, {"error": "Missing file content."})
                        return
                    headers, rows = parse_tabular_bytes(
                        filename, base64.b64decode(content_b64)
                    )

                grouped, _ = group_rows_by_code(rows)
                user_rows = grouped.get(user_code)
                if not user_rows:
                    self._send_json(404, {"error": f"User code '{user_code}' not found."})
                    return

                comp_stats, rater_avgs = build_report_payload(headers, user_rows)
                pdf_bytes = render_360_report_pdf_bytes(user_code, comp_stats, rater_avgs)

                safe_code = re.sub(r"[^A-Za-z0-9_-]+", "_", user_code) or "user"
                disposition = "inline" if data.get("preview") else "attachment"

                self.send_response(200)
                self.send_header("Content-Type", "application/pdf")
                self.send_header(
                    "Content-Disposition",
                    f'{disposition}; filename="360_Report_{safe_code}.pdf"',
                )
                self.send_header("Content-Length", str(len(pdf_bytes)))
                self.end_headers()
                self.wfile.write(pdf_bytes)
                return

            self._send_json(404, {"error": f"Not found: {path}"})
        except ValueError as exc:
            self._send_json(400, {"error": str(exc)})
        except Exception as exc:
            self._send_json(500, {"error": f"Server error: {exc}"})
