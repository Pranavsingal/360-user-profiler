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
    _detect_layout,
    build_report_payload,
    group_rows_by_code,
    index_sheet2_by_code,
    load_tabular_file_with_meta,
    parse_tabular_bytes_with_meta,
)
from report_docx import render_360_report_docx_bytes  # noqa: E402
from report_pdf import render_360_report_pdf_bytes  # noqa: E402

SAMPLE_FILE = (
    os.path.join(ROOT_DIR, "Raw Data sample.xlsx")
    if os.path.exists(os.path.join(ROOT_DIR, "Raw Data sample.xlsx"))
    else os.path.join(ROOT_DIR, "sample_data.csv")
)
SAMPLE_SHEET2_FILE = os.path.join(ROOT_DIR, "sample_data_sheet2.csv")
INDEX_HTML = os.path.join(ROOT_DIR, "public", "index.html")


def _load_sample_with_meta() -> tuple[list[str], list[list[str]], list[str], list[list[str]]]:
    headers, rows, s2_h, s2_r = load_tabular_file_with_meta(SAMPLE_FILE)
    if not s2_h and os.path.exists(SAMPLE_SHEET2_FILE):
        s2_h, s2_r, _, _ = load_tabular_file_with_meta(SAMPLE_SHEET2_FILE)
    return headers, rows, s2_h, s2_r


def _build_response_payload(
    filename: str,
    headers: list[str],
    rows: list[list[str]],
    s2_headers: list[str] | None = None,
    s2_rows: list[list[str]] | None = None,
) -> dict:
    grouped, sorted_codes = group_rows_by_code(rows)
    s2_index = index_sheet2_by_code(s2_headers or [], s2_rows or [])
    _code_col, name_col, _comp_col, stmt_col = _detect_layout(headers)

    users = []
    for code in sorted_codes:
        user_rows = grouped[code]
        user_name = ""
        if name_col is not None and user_rows and len(user_rows[0]) > name_col:
            user_name = user_rows[0][name_col].strip()

        comp_stats, rater_avgs = build_report_payload(headers, user_rows)
        sheet2_pairs = s2_index.get(code.strip().lower(), [])
        users.append(
            {
                "code": code,
                "name": user_name,
                "row_count": len(user_rows),
                "comp_stats": comp_stats,
                "rater_avgs": [[name, val] for name, val in rater_avgs],
                "sheet2_info": [[k, v] for k, v in sheet2_pairs],
                "rows": user_rows,
            }
        )
    return {
        "filename": filename,
        "headers": headers,
        "has_statements": stmt_col is not None,
        "has_sheet2": bool(s2_headers),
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
                    headers, rows, s2_h, s2_r = _load_sample_with_meta()
                    sample_name = os.path.basename(SAMPLE_FILE)
                    self._send_json(
                        200, _build_response_payload(sample_name, headers, rows, s2_h, s2_r)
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
                headers, rows, s2_h, s2_r = parse_tabular_bytes_with_meta(
                    filename, base64.b64decode(content_b64)
                )
                s2_b64 = data.get("sheet2_content_base64") or ""
                if not s2_h and s2_b64:
                    s2_fn = (data.get("sheet2_filename") or "sheet2.csv").strip()
                    s2_h, s2_r, _, _ = parse_tabular_bytes_with_meta(
                        s2_fn, base64.b64decode(s2_b64)
                    )
                self._send_json(
                    200, _build_response_payload(filename, headers, rows, s2_h, s2_r)
                )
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
                    headers, rows, s2_h, s2_r = _load_sample_with_meta()
                else:
                    filename = (data.get("filename") or "upload.xlsx").strip()
                    content_b64 = data.get("content_base64") or ""
                    if not content_b64:
                        self._send_json(400, {"error": "Missing file content."})
                        return
                    headers, rows, s2_h, s2_r = parse_tabular_bytes_with_meta(
                        filename, base64.b64decode(content_b64)
                    )
                    s2_b64 = data.get("sheet2_content_base64") or ""
                    if not s2_h and s2_b64:
                        s2_fn = (data.get("sheet2_filename") or "sheet2.csv").strip()
                        s2_h, s2_r, _, _ = parse_tabular_bytes_with_meta(
                            s2_fn, base64.b64decode(s2_b64)
                        )

                grouped, _ = group_rows_by_code(rows)
                user_rows = grouped.get(user_code)
                if not user_rows:
                    self._send_json(404, {"error": f"User code '{user_code}' not found."})
                    return

                _code_col, name_col, _comp_col, _stmt_col = _detect_layout(headers)
                user_name = ""
                if name_col is not None and user_rows and len(user_rows[0]) > name_col:
                    user_name = user_rows[0][name_col].strip()

                s2_index = index_sheet2_by_code(s2_h or [], s2_r or [])
                sheet2_pairs = s2_index.get(user_code.strip().lower(), [])
                month_year = str(data.get("month_year") or "").strip()

                comp_stats, rater_avgs = build_report_payload(headers, user_rows)
                fmt = str(data.get("format") or "pdf").strip().lower()
                safe_code = re.sub(r"[^A-Za-z0-9_-]+", "_", user_code) or "user"

                if fmt == "docx":
                    docx_bytes = render_360_report_docx_bytes(
                        user_code,
                        comp_stats,
                        rater_avgs,
                        user_name=user_name,
                        month_year=month_year,
                        sheet2_info=sheet2_pairs,
                    )
                    self.send_response(200)
                    self.send_header(
                        "Content-Type",
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )
                    self.send_header(
                        "Content-Disposition",
                        f'attachment; filename="360_Report_{safe_code}.docx"',
                    )
                    self.send_header("Content-Length", str(len(docx_bytes)))
                    self.end_headers()
                    self.wfile.write(docx_bytes)
                    return

                pdf_bytes = render_360_report_pdf_bytes(
                    user_code,
                    comp_stats,
                    rater_avgs,
                    user_name=user_name,
                    month_year=month_year,
                    sheet2_info=sheet2_pairs,
                )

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
