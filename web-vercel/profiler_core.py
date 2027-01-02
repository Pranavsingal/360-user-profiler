from __future__ import annotations

import csv
import io
import os
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET
import zipfile

NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

COMPETENCY_ORDER = [
    "Result Orientation",
    "Team Orientation",
    "Problem Solving",
    "Innovation & Creativity",
    "Decision Making",
    "Digital Fluency",
]

COMPETENCY_COLORS = {
    "result orientation": "#DCE4F7",
    "team orientation": "#FDE5D6",
    "problem solving": "#E4F2DA",
    "innovation & creativity": "#DCE4F7",
    "decision making": "#F9B4A4",
    "digital fluency": "#FAD4B0",
}

RATER_ORDER = [
    "Self",
    "Reporting Manager",
    "Manager of Manager",
    "Peers",
    "Direct Reportee",
]


def col_ref_to_index(cell_ref: str) -> int:
    """Convert an Excel cell reference like 'AB12' to a 0-based column index."""
    match = re.match(r"([A-Za-z]+)", cell_ref or "")
    if not match:
        return 0
    col_str = match.group(1).upper()
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _parse_worksheet_xml(
    ws_xml_bytes: bytes, shared_strings: list[str]
) -> tuple[list[str], list[list[str]]]:
    """Parse a single worksheet XML into (headers, data_rows)."""
    ws_root = ET.fromstring(ws_xml_bytes)
    raw_rows: list[list[str]] = []

    for row_el in ws_root.findall(".//s:row", NS):
        row_dict: dict[int, str] = {}
        for cell_el in row_el.findall("s:c", NS):
            ref = cell_el.attrib.get("r", "")
            col_idx = col_ref_to_index(ref) if ref else len(row_dict)
            cell_type = cell_el.attrib.get("t", "")
            v_el = cell_el.find("s:v", NS)
            is_el = cell_el.find("s:is", NS)

            val = ""
            if cell_type == "s" and v_el is not None and v_el.text is not None:
                s_idx = int(v_el.text)
                val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
            elif cell_type == "inlineStr" and is_el is not None:
                val = "".join(t.text or "" for t in is_el.findall(".//s:t", NS))
            elif v_el is not None and v_el.text is not None:
                val = v_el.text

            val = val.strip()
            if val:
                row_dict[col_idx] = val

        if row_dict:
            raw_rows.append(
                [row_dict.get(i, "") for i in range(max(row_dict.keys()) + 1)]
            )

    if not raw_rows:
        return [], []

    max_cols = max(len(r) for r in raw_rows)
    normalized = [r + [""] * (max_cols - len(r)) for r in raw_rows]

    header_idx = 0
    for idx, row in enumerate(normalized):
        if sum(1 for cell in row if cell) >= 2:
            header_idx = idx
            break

    headers = [
        h if h else f"Column {i + 1}" for i, h in enumerate(normalized[header_idx])
    ]
    data_rows = [
        row for row in normalized[header_idx + 1 :] if any(cell != "" for cell in row)
    ]
    return headers, data_rows


def _parse_xlsx_zip_all_sheets(
    zf: zipfile.ZipFile,
) -> tuple[list[str], list[list[str]], list[str], list[list[str]]]:
    """Read Sheet 1 (main data) and optional Sheet 2 (rater counts/summary) from an .xlsx ZipFile."""
    shared_strings: list[str] = []
    if "xl/sharedStrings.xml" in zf.namelist():
        ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        for si in ss_root.findall("s:si", NS):
            text = "".join(t.text or "" for t in si.findall(".//s:t", NS))
            shared_strings.append(text)

    ws_files = sorted(
        (n for n in zf.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)),
        key=lambda n: int(re.search(r"sheet(\d+)\.xml$", n).group(1)),
    )
    if not ws_files:
        raise ValueError("No worksheets found in the Excel file.")

    headers, data_rows = _parse_worksheet_xml(zf.read(ws_files[0]), shared_strings)
    if not headers:
        raise ValueError("The first worksheet is empty.")

    s2_headers: list[str] = []
    s2_rows: list[list[str]] = []
    if len(ws_files) >= 2:
        s2_headers, s2_rows = _parse_worksheet_xml(zf.read(ws_files[1]), shared_strings)

    return headers, data_rows, s2_headers, s2_rows


def parse_tabular_bytes_with_meta(
    filename: str, data: bytes
) -> tuple[list[str], list[list[str]], list[str], list[list[str]]]:
    """Parse .xlsx, .xlsm, or .csv bytes into (headers, rows, sheet2_headers, sheet2_rows)."""
    ext = os.path.splitext(filename)[1].lower()
    if ext == ".csv":
        text = data.decode("utf-8-sig")
        rows = [
            [cell.strip() for cell in row]
            for row in csv.reader(io.StringIO(text))
            if any(cell.strip() for cell in row)
        ]
        if not rows:
            raise ValueError("The CSV file is empty.")
        max_cols = max(len(r) for r in rows)
        rows = [r + [""] * (max_cols - len(r)) for r in rows]
        return rows[0], rows[1:], [], []

    if ext in (".xlsx", ".xlsm"):
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            return _parse_xlsx_zip_all_sheets(zf)

    raise ValueError(f"Unsupported file format: {ext}. Please select .xlsx or .csv.")


def parse_tabular_bytes(filename: str, data: bytes) -> tuple[list[str], list[list[str]]]:
    """Parse .xlsx, .xlsm, or .csv bytes into (headers, data_rows)."""
    headers, rows, _, _ = parse_tabular_bytes_with_meta(filename, data)
    return headers, rows


def load_tabular_file_with_meta(
    file_path: str,
) -> tuple[list[str], list[list[str]], list[str], list[list[str]]]:
    """Load .xlsx or .csv file from disk, copying to temp if locked by Excel."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".csv", ".xlsx", ".xlsm"):
        try:
            with open(file_path, "rb") as f:
                return parse_tabular_bytes_with_meta(file_path, f.read())
        except PermissionError:
            fd, tmp_path = tempfile.mkstemp(suffix=ext)
            os.close(fd)
            try:
                shutil.copy2(file_path, tmp_path)
                with open(tmp_path, "rb") as f:
                    return parse_tabular_bytes_with_meta(file_path, f.read())
            finally:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)

    raise ValueError(f"Unsupported file format: {ext}. Please select .xlsx or .csv.")


def load_tabular_file(file_path: str) -> tuple[list[str], list[list[str]]]:
    """Load .xlsx or .csv file from disk into (headers, data_rows)."""
    headers, rows, _, _ = load_tabular_file_with_meta(file_path)
    return headers, rows


def natural_sort_key(code: str) -> tuple:
    """Sort numeric codes numerically and text codes case-insensitively."""
    parts = re.split(r"(\d+)", code.strip())
    key = []
    for part in parts:
        if part.isdigit():
            key.append((0, int(part), ""))
        else:
            key.append((1, 0, part.lower()))
    return tuple(key)


def group_rows_by_code(rows: list[list[str]]) -> tuple[dict[str, list[list[str]]], list[str]]:
    """Group data rows by Column A (user code) and return (grouped_dict, sorted_codes)."""
    grouped: dict[str, list[list[str]]] = {}
    for r in rows:
        code = r[0].strip() if r else ""
        if not code:
            continue
        grouped.setdefault(code, []).append(r)
    sorted_codes = sorted(grouped.keys(), key=natural_sort_key)
    return grouped, sorted_codes


def index_sheet2_by_code(
    s2_headers: list[str], s2_rows: list[list[str]]
) -> dict[str, list[tuple[str, str]]]:
    """Map user code (lowercased) to ordered [(header, value), ...] pairs from Sheet 2."""
    if not s2_headers or not s2_rows:
        return {}
    code_col = 0
    for idx, h in enumerate(s2_headers):
        if h.strip().lower() in ("code", "user code", "emp code", "employee code"):
            code_col = idx
            break

    result: dict[str, list[tuple[str, str]]] = {}
    for r in s2_rows:
        if code_col >= len(r):
            continue
        code = r[code_col].strip().lower()
        if not code:
            continue
        pairs: list[tuple[str, str]] = []
        for idx, h in enumerate(s2_headers):
            if idx == code_col:
                continue
            val = r[idx].strip() if idx < len(r) else ""
            if val != "":
                pairs.append((h.strip(), val))
        result[code] = pairs
    return result


def get_rater_columns(headers: list[str]) -> list[tuple[str, int | None]]:
    """Return ordered (display_name, col_idx) pairs for rater categories starting at Column D."""
    header_map: dict[str, int] = {}
    for idx in range(3, len(headers)):
        norm = " ".join(headers[idx].strip().lower().split())
        if norm and norm not in header_map:
            header_map[norm] = idx

    raters: list[tuple[str, int | None]] = []
    used_indices: set[int] = set()
    for name in RATER_ORDER:
        norm = " ".join(name.lower().split())
        col_idx = header_map.get(norm)
        if col_idx is not None:
            used_indices.add(col_idx)
            raters.append((name, col_idx))

    for idx in range(3, len(headers)):
        if idx not in used_indices and headers[idx].strip():
            raters.append((headers[idx].strip(), idx))
    return raters


def _detect_layout(headers: list[str]) -> tuple[int, int | None, int, int | None]:
    """Return (code_col, name_col, comp_col, stmt_col) based on headers."""
    h1 = headers[1].strip().lower() if len(headers) > 1 else ""
    h2 = headers[2].strip().lower() if len(headers) > 2 else ""
    if "statement" in h2:
        return 0, None, 1, 2
    if "competency" in h2 or "name" in h1:
        return 0, 1, 2, None
    return 0, 1, 2, None


def compute_competency_stats(
    comp_rows: list[list[str]], rater_cols: list[tuple[str, int | None]]
) -> tuple[list[float | None], float | None, float | None]:
    """Return (per_row_avgs, total_avg_of_row_avgs, self_avg)."""
    row_avgs: list[float | None] = []
    self_scores: list[float] = []

    self_col_idx: int | None = None
    for name, c_idx in rater_cols:
        if name.lower() == "self":
            self_col_idx = c_idx
            break

    for cr in comp_rows:
        vals: list[float] = []
        for _name, c_idx in rater_cols:
            if c_idx is not None and c_idx < len(cr) and cr[c_idx]:
                try:
                    vals.append(float(cr[c_idx]))
                except ValueError:
                    pass
        row_avgs.append(sum(vals) / len(vals) if vals else None)

        if self_col_idx is not None and self_col_idx < len(cr) and cr[self_col_idx]:
            try:
                self_scores.append(float(cr[self_col_idx]))
            except ValueError:
                pass

    valid_avgs = [a for a in row_avgs if a is not None]
    total_avg = sum(valid_avgs) / len(valid_avgs) if valid_avgs else None
    self_avg = sum(self_scores) / len(self_scores) if self_scores else None
    return row_avgs, total_avg, self_avg


def _to_float(raw: str | None) -> float | None:
    if raw is None:
        return None
    s = str(raw).strip()
    if not s or s.upper() in {"N/A", "NA", "-", "NULL", "NONE"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _norm_header_map(headers: list[str]) -> dict[str, int]:
    return {" ".join(h.strip().lower().split()): i for i, h in enumerate(headers) if h.strip()}


def is_consolidated_format(headers: list[str]) -> bool:
    """Return True when headers follow the wide Consolidated Review Report format."""
    hmap = _norm_header_map(headers)
    return "competency 1 | name" in hmap and "employee number" in hmap


def extract_consolidated_response_rates(
    headers: list[str], row: list[str]
) -> list[tuple[str, str]]:
    """Extract Page 2 Response Rate pairs from a Consolidated Review Report row."""
    hmap = _norm_header_map(headers)

    def _cell(key: str) -> str:
        idx = hmap.get(key)
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    def _submitted_flag(status_key: str, rating_key: str) -> str:
        st = _cell(status_key).lower()
        if st == "submitted":
            return "1"
        if _to_float(_cell(rating_key)) is not None:
            return "1"
        return "0"

    def _recv_count(recv_key: str, cnt_key: str) -> str:
        recv = _cell(recv_key)
        cnt = _cell(cnt_key)
        if recv and cnt:
            return f"{recv} / {cnt}"
        return recv or cnt or "0"

    return [
        ("Self", _submitted_flag("self | status", "self | overall rating")),
        ("Reporting Manager", _submitted_flag("reporting manager | status", "reporting manager | overall rating")),
        ("L2 Manager", _recv_count("l2 manager | responses received", "l2 manager | reviewer count")),
        ("Peers", _recv_count("peers | responses received", "peers | reviewer count")),
        ("Direct Reportees", _recv_count("reportees | responses received", "reportees | reviewer count")),
    ]


def _clean_competency_name(raw: str) -> str:
    name = re.sub(r"\s*-\s*Level\s*\d+\s*$", "", raw.strip(), flags=re.IGNORECASE).strip()
    if name.lower() == "accountability & team orientation":
        return "Team Orientation"
    return name


def _build_consolidated_report_payload(
    headers: list[str], rows: list[list[str]]
) -> tuple[list[dict], list[tuple[str, float | None]]]:
    """Build (comp_stats, rater_avgs) from a Consolidated Review Report row."""
    if not rows:
        return [], []
    row = rows[0]
    hmap = _norm_header_map(headers)

    def _cell(key: str) -> str:
        idx = hmap.get(key)
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    comp_nums: list[int] = []
    for h_norm in hmap:
        m = re.match(r"^competency\s+(\d+)\s+\|\s+name$", h_norm)
        if m:
            comp_nums.append(int(m.group(1)))
    comp_nums.sort()

    raw_comps: list[dict] = []
    for n in comp_nums:
        raw_name = _cell(f"competency {n} | name")
        if not raw_name:
            continue
        comp_title = _clean_competency_name(raw_name)
        comp_key = comp_title.lower()

        self_val = _to_float(_cell(f"competency {n} | self | rating"))
        rm_val = _to_float(_cell(f"competency {n} | reporting manager | rating"))
        l2_val = _to_float(_cell(f"competency {n} | l2 manager | average rating"))
        peers_val = _to_float(_cell(f"competency {n} | peers | average rating"))
        rep_val = _to_float(_cell(f"competency {n} | reportees | average rating"))

        rater_scores: dict[str, float | None] = {
            "Self": self_val,
            "Reporting Manager": rm_val,
            "L2 Manager": l2_val,
            "Peers": peers_val,
            "Direct Reportees": rep_val,
        }

        valid_all = [v for v in rater_scores.values() if v is not None]
        total_avg = (
            sum(valid_all) / len(valid_all)
            if valid_all
            else _to_float(_cell(f"competency {n} | overall rating"))
        )

        non_self = [v for k, v in rater_scores.items() if k != "Self" and v is not None]
        all_except_self_avg = sum(non_self) / len(non_self) if non_self else None

        lowest_name = ""
        lowest_score: float | None = None
        for r_name, r_val in rater_scores.items():
            if r_val is not None and (lowest_score is None or r_val < lowest_score):
                lowest_score = r_val
                lowest_name = f"{r_name} ({r_val:.2f})"

        raw_comps.append(
            {
                "name": comp_title,
                "color": COMPETENCY_COLORS.get(comp_key, "#E5E7EB"),
                "total_avg": total_avg,
                "self_avg": self_val,
                "all_except_self_avg": all_except_self_avg,
                "lowest_rater": lowest_name,
                "rater_scores": rater_scores,
                "statements": [],
            }
        )

    order_map = {name.lower(): idx for idx, name in enumerate(COMPETENCY_ORDER)}
    comp_stats = sorted(raw_comps, key=lambda c: order_map.get(c["name"].lower(), 999))

    summary_map = [
        ("Self", "competencies | self rating"),
        ("Reporting Manager", "competencies | reporting manager rating"),
        ("L2 Manager", "competencies | l2 manager rating"),
        ("Peers", "competencies | peers rating"),
        ("Direct Reportees", "competencies | reportees rating"),
    ]
    rater_avgs: list[tuple[str, float | None]] = []
    for label, col_key in summary_map:
        val = _to_float(_cell(col_key))
        if val is None:
            comp_vals = [c["rater_scores"][label] for c in comp_stats if c["rater_scores"].get(label) is not None]
            val = sum(comp_vals) / len(comp_vals) if comp_vals else None
        rater_avgs.append((label, val))

    return comp_stats, rater_avgs


def build_report_payload(
    headers: list[str], rows: list[list[str]]
) -> tuple[list[dict], list[tuple[str, float | None]]]:
    """Build (comp_stats, rater_avgs) for a single user's rows."""
    if is_consolidated_format(headers):
        return _build_consolidated_report_payload(headers, rows)
    rater_cols = get_rater_columns(headers)
    _code_col, _name_col, comp_col, stmt_col = _detect_layout(headers)

    by_comp: dict[str, list[list[str]]] = {}
    display_names: dict[str, str] = {}
    for r in rows:
        comp_raw = r[comp_col].strip() if len(r) > comp_col else "Uncategorized"
        comp_key = comp_raw.lower()
        by_comp.setdefault(comp_key, []).append(r)
        display_names.setdefault(comp_key, comp_raw)

    ordered_keys: list[str] = []
    for canonical in COMPETENCY_ORDER:
        k = canonical.lower()
        if k in by_comp:
            ordered_keys.append(k)
    for k in by_comp:
        if k not in ordered_keys:
            ordered_keys.append(k)

    self_col_idx: int | None = None
    for name, c_idx in rater_cols:
        if name.lower() == "self":
            self_col_idx = c_idx
            break

    comp_stats: list[dict] = []
    for comp_key in ordered_keys:
        comp_rows = by_comp[comp_key]
        comp_title = display_names.get(comp_key, comp_key.title())

        row_avgs, total_avg, self_avg = compute_competency_stats(
            comp_rows, rater_cols
        )

        # Capture per-rater scores on the competency row (used when there are no statements)
        rater_scores: dict[str, float | None] = {}
        non_self_vals: list[float] = []
        lowest_name = ""
        lowest_score: float | None = None
        for r_name, c_idx in rater_cols:
            vals_for_rater = []
            if c_idx is not None:
                for cr in comp_rows:
                    if c_idx < len(cr) and cr[c_idx]:
                        try:
                            vals_for_rater.append(float(cr[c_idx]))
                        except ValueError:
                            pass
            r_val = sum(vals_for_rater) / len(vals_for_rater) if vals_for_rater else None
            rater_scores[r_name] = r_val
            if r_val is not None and r_name.lower() != "self":
                non_self_vals.append(r_val)
            if r_val is not None and (lowest_score is None or r_val < lowest_score):
                lowest_score = r_val
                lowest_name = f"{r_name} ({r_val:.2f})"

        all_except_self_avg = (
            sum(non_self_vals) / len(non_self_vals) if non_self_vals else None
        )

        statements_data = []
        if stmt_col is not None:
            for s_idx, cr in enumerate(comp_rows):
                s_val: float | None = None
                if self_col_idx is not None and self_col_idx < len(cr) and cr[self_col_idx]:
                    try:
                        s_val = float(cr[self_col_idx])
                    except ValueError:
                        pass

                st_lowest_name = ""
                st_lowest_score: float | None = None
                for r_name, c_idx in rater_cols:
                    if c_idx is not None and c_idx < len(cr) and cr[c_idx]:
                        try:
                            val = float(cr[c_idx])
                            if st_lowest_score is None or val < st_lowest_score:
                                st_lowest_score = val
                                st_lowest_name = f"{r_name} ({val:.2f})"
                        except ValueError:
                            pass

                statements_data.append(
                    {
                        "text": cr[stmt_col] if len(cr) > stmt_col else "",
                        "self": s_val,
                        "avg": row_avgs[s_idx],
                        "lowest_rater": st_lowest_name,
                    }
                )

        comp_stats.append(
            {
                "name": comp_title,
                "color": COMPETENCY_COLORS.get(comp_key, "#E5E7EB"),
                "total_avg": total_avg,
                "self_avg": self_avg,
                "all_except_self_avg": all_except_self_avg,
                "lowest_rater": lowest_name,
                "rater_scores": rater_scores,
                "statements": statements_data,
            }
        )

    rater_avgs: list[tuple[str, float | None]] = []
    for r_name, c_idx in rater_cols:
        vals = []
        if c_idx is not None:
            for r in rows:
                if c_idx < len(r) and r[c_idx]:
                    try:
                        vals.append(float(r[c_idx]))
                    except ValueError:
                        pass
        rater_avgs.append((r_name, sum(vals) / len(vals) if vals else None))

    return comp_stats, rater_avgs
