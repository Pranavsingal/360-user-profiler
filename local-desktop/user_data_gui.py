import csv
import os
import re
import shutil
import tempfile
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image, ImageTk
from report_pdf import build_360_report_pages, save_360_report_pdf


NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

COMPETENCY_ORDER = [
    "Result Orientation",
    "Accountability & Team Orientation",
    "Problem Solving",
    "Innovation & Creativity",
    "Decision Making",
    "Digital Fluency",
]

COMPETENCY_COLORS = {
    "result orientation": "#DCE4F7",
    "accountability & team orientation": "#FDE5D6",
    "problem solving": "#E4F2DA",
    "innovation & creativity": "#DCE4F7",
    "decision making": "#F9B4A4",
    "digital fluency": "#FAD4B0",
}

RATER_ORDER = [
    "Self",
    "Reporting Manager",
    "Manager of Manager",
    "Department Head",
    "Peers",
    "External",
    "Sub Ordinates",
]

# Standard expected benchmarks:
#   "statements": Average Score Except (per statement in order)
#   "competency": All Except Self (overall competency benchmark)
STANDARD_BENCHMARKS: dict[str, dict] = {
    "result orientation": {"statements": [3.2, 3.0, 3.0], "competency": 3.1},
    "accountability & team orientation": {"statements": [3.6, 3.6, 3.0], "competency": 3.4},
    "problem solving": {"statements": [2.6, 2.6, 2.4], "competency": 2.5},
    "innovation & creativity": {"statements": [3.2, 1.8, 4.4], "competency": 3.1},
    "decision making": {"statements": [3.0, 3.4, 3.4], "competency": 3.3},
    "digital fluency": {"statements": [3.2, 2.6, 3.2], "competency": 3.0},
}


def format_diff(actual: float | None, standard: float | None) -> tuple[str, str, str]:
    """Return (text, fg_color, bg_color) comparing actual vs standard."""
    if actual is None or standard is None:
        return ("-", "#64748b", "#f1f5f9")
    diff = actual - standard
    if diff > 0.005:
        return (f"+{diff:.2f} ▲ (Above)", "#15803d", "#dcfce7")
    if diff < -0.005:
        return (f"{diff:.2f} ▼ (Below)", "#b91c1c", "#fee2e2")
    return ("0.00 ● (On Par)", "#1d4ed8", "#dbeafe")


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


def _parse_xlsx_from_path(path: str) -> tuple[list[str], list[list[str]]]:
    """Read the first worksheet of an .xlsx file without requiring openpyxl."""
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("s:si", NS):
                text = "".join(t.text or "" for t in si.findall(".//s:t", NS))
                shared_strings.append(text)

        ws_files = sorted(
            n for n in zf.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)
        )
        if not ws_files:
            raise ValueError("No worksheets found in the Excel file.")

        ws_root = ET.fromstring(zf.read(ws_files[0]))
        raw_rows: list[list[str]] = []
        max_cols = 0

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
                    if col_idx + 1 > max_cols:
                        max_cols = col_idx + 1

            if row_dict:
                raw_rows.append(
                    [row_dict.get(i, "") for i in range(max(row_dict.keys()) + 1)]
                )

    if not raw_rows:
        raise ValueError("The worksheet is empty.")

    # Normalize all rows to the same column width
    max_cols = max(len(r) for r in raw_rows)
    normalized = [r + [""] * (max_cols - len(r)) for r in raw_rows]

    # Find header row: first row with at least 2 non-empty cells (or first non-empty row)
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


def load_tabular_file(file_path: str) -> tuple[list[str], list[list[str]]]:
    """Load .xlsx or .csv file, copying to temp if locked by Excel."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".csv":
        with open(file_path, "r", encoding="utf-8-sig", newline="") as f:
            rows = [
                [cell.strip() for cell in row]
                for row in csv.reader(f)
                if any(cell.strip() for cell in row)
            ]
        if not rows:
            raise ValueError("The CSV file is empty.")
        max_cols = max(len(r) for r in rows)
        rows = [r + [""] * (max_cols - len(r)) for r in rows]
        return rows[0], rows[1:]

    if ext in (".xlsx", ".xlsm"):
        try:
            return _parse_xlsx_from_path(file_path)
        except PermissionError:
            # Excel often locks open workbooks; copy to temp to read safely.
            fd, tmp_path = tempfile.mkstemp(suffix=ext)
            os.close(fd)
            try:
                shutil.copy2(file_path, tmp_path)
                return _parse_xlsx_from_path(tmp_path)
            finally:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)

    raise ValueError(f"Unsupported file format: {ext}. Please select .xlsx or .csv.")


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


class UserDataExplorerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("User Data Explorer — 360° Feedback Lookup")
        self.root.geometry("1180x720")
        self.root.minsize(920, 580)

        self.headers: list[str] = []
        self.all_rows: list[list[str]] = []
        self.grouped_users: dict[str, list[list[str]]] = {}
        self.sorted_codes: list[str] = []
        self.current_rows: list[list[str]] = []
        self.current_file: str = ""
        self.view_mode: str = "cards"  # "cards", "table", or "report"
        self.active_user_codes: list[str] = []
        self._report_photo_refs: list[ImageTk.PhotoImage] = []

        self._configure_styles()
        self._build_ui()

    def _configure_styles(self) -> None:
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")

        self.root.configure(bg="#f4f6f9")
        style.configure("TFrame", background="#f4f6f9")
        style.configure("Card.TFrame", background="#ffffff", relief="solid", borderwidth=1)
        style.configure("TLabel", background="#f4f6f9", foreground="#1f2937", font=("Segoe UI", 10))
        style.configure("Title.TLabel", background="#f4f6f9", foreground="#111827", font=("Segoe UI", 15, "bold"))
        style.configure("Muted.TLabel", background="#f4f6f9", foreground="#6b7280", font=("Segoe UI", 9))
        style.configure("Badge.TLabel", background="#e0e7ff", foreground="#1e40af", font=("Segoe UI", 10, "bold"), padding=(10, 4))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(12, 6))
        style.configure("TButton", font=("Segoe UI", 9), padding=(8, 5))
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=26, background="#ffffff", fieldbackground="#ffffff")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#e5e7eb", foreground="#111827")

    def _build_ui(self) -> None:
        # Top Header Bar
        top_bar = ttk.Frame(self.root, padding=(14, 12, 14, 6))
        top_bar.pack(fill="x")

        ttk.Label(top_bar, text="User Data Explorer", style="Title.TLabel").pack(side="left")

        self.file_label = ttk.Label(top_bar, text="No file loaded", style="Muted.TLabel")
        self.file_label.pack(side="left", padx=(14, 0))

        self.total_rows_badge = ttk.Label(top_bar, text="Total Rows: 0", style="Badge.TLabel")
        self.total_rows_badge.pack(side="right", padx=(6, 0))

        self.total_users_badge = ttk.Label(top_bar, text="Total Users: 0", style="Badge.TLabel")
        self.total_users_badge.pack(side="right", padx=(6, 0))

        ttk.Button(
            top_bar,
            text="Upload Data (.xlsx / .csv)",
            style="Primary.TButton",
            command=self.upload_file,
        ).pack(side="right", padx=(0, 12))

        # Search & Action Bar
        search_bar = ttk.Frame(self.root, padding=(14, 6, 14, 8))
        search_bar.pack(fill="x")

        ttk.Label(search_bar, text="Search Code (Column A):").pack(side="left")

        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_bar, textvariable=self.search_var, width=24, font=("Segoe UI", 10))
        self.search_entry.pack(side="left", padx=(8, 6))
        self.search_entry.bind("<Return>", lambda _e: self.search_code())

        ttk.Button(search_bar, text="Search", command=self.search_code).pack(side="left", padx=(0, 4))
        ttk.Button(search_bar, text="Show All", command=self.show_all_data).pack(side="left", padx=(0, 4))
        ttk.Button(search_bar, text="Clear", command=self.clear_search).pack(side="left")

        self.export_btn = ttk.Button(
            search_bar,
            text="Export CSV",
            command=self.export_displayed,
            state="disabled",
        )
        self.export_btn.pack(side="right")

        self.pdf_btn = ttk.Button(
            search_bar,
            text="Download 360° Report (PDF)",
            style="Primary.TButton",
            command=self.download_360_report_pdf,
            state="disabled",
        )
        self.pdf_btn.pack(side="right", padx=(0, 6))

        self.report_btn = ttk.Button(
            search_bar,
            text="Preview 360° Report",
            command=self.preview_360_report,
            state="disabled",
        )
        self.report_btn.pack(side="right", padx=(0, 6))

        # Main Split Area
        paned = ttk.PanedWindow(self.root, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=14, pady=(0, 12))

        # Left Panel: Collected & Sorted Users
        left_frame = ttk.Frame(paned, padding=(0, 0, 6, 0))
        paned.add(left_frame, weight=1)

        ttk.Label(left_frame, text="Collected Users (Sorted by Code)", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 4))

        user_list_frame = ttk.Frame(left_frame)
        user_list_frame.pack(fill="both", expand=True)

        self.user_tree = ttk.Treeview(
            user_list_frame,
            columns=("code", "count"),
            show="headings",
            selectmode="browse",
        )
        self.user_tree.heading("code", text="User Code")
        self.user_tree.heading("count", text="Entries")
        self.user_tree.column("code", width=120, anchor="w")
        self.user_tree.column("count", width=70, anchor="center")

        user_scroll = ttk.Scrollbar(user_list_frame, orient="vertical", command=self.user_tree.yview)
        self.user_tree.configure(yscrollcommand=user_scroll.set)
        self.user_tree.pack(side="left", fill="both", expand=True)
        user_scroll.pack(side="right", fill="y")
        self.user_tree.bind("<<TreeviewSelect>>", self.on_user_select)

        # Right Panel: Filtered Data & Summary
        right_frame = ttk.Frame(paned, padding=(6, 0, 0, 0))
        paned.add(right_frame, weight=4)

        summary_bar = ttk.Frame(right_frame)
        summary_bar.pack(fill="x", pady=(0, 6))

        self.summary_label = ttk.Label(
            summary_bar,
            text="Upload an Excel (.xlsx) or CSV file to collect users and search by Column A code.",
            font=("Segoe UI", 10, "bold"),
        )
        self.summary_label.pack(side="left", fill="x", expand=True)

        self.view_toggle_btn = ttk.Button(
            summary_bar,
            text="Switch to Table View",
            command=self.toggle_view_mode,
        )
        self.view_toggle_btn.pack(side="right")

        self.content_container = ttk.Frame(right_frame)
        self.content_container.pack(fill="both", expand=True)

        # --- Cards View (Scrollable Canvas) ---
        self.cards_frame = ttk.Frame(self.content_container)
        self.cards_canvas = tk.Canvas(
            self.cards_frame, bg="#f4f6f9", highlightthickness=0
        )
        self.cards_scrollbar = ttk.Scrollbar(
            self.cards_frame, orient="vertical", command=self.cards_canvas.yview
        )
        self.cards_inner = ttk.Frame(self.cards_canvas)
        self.cards_window_id = self.cards_canvas.create_window(
            (0, 0), window=self.cards_inner, anchor="nw"
        )
        self.cards_canvas.configure(yscrollcommand=self.cards_scrollbar.set)

        self.cards_canvas.pack(side="left", fill="both", expand=True)
        self.cards_scrollbar.pack(side="right", fill="y")

        self.cards_inner.bind(
            "<Configure>",
            lambda _e: self.cards_canvas.configure(
                scrollregion=self.cards_canvas.bbox("all")
            ),
        )
        self.cards_canvas.bind(
            "<Configure>",
            lambda e: self.cards_canvas.itemconfigure(
                self.cards_window_id, width=e.width
            ),
        )
        self.cards_canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        # --- Table View ---
        self.table_container = ttk.Frame(self.content_container)

        table_frame = ttk.Frame(self.table_container)
        table_frame.pack(fill="both", expand=True)

        self.data_tree = ttk.Treeview(table_frame, show="headings", selectmode="browse")
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.data_tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.data_tree.xview)
        self.data_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.data_tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.data_tree.bind("<<TreeviewSelect>>", self.on_row_select)

        detail_frame = ttk.Frame(self.table_container, padding=(0, 6, 0, 0))
        detail_frame.pack(fill="x")
        ttk.Label(detail_frame, text="Selected Row Details:", style="Muted.TLabel").pack(anchor="w")
        self.detail_text = tk.Text(
            detail_frame,
            height=4,
            wrap="word",
            font=("Segoe UI", 9),
            bg="#ffffff",
            fg="#111827",
            relief="solid",
            borderwidth=1,
            state="disabled",
        )
        self.detail_text.pack(fill="x", pady=(2, 0))

        # --- 360° Report Preview View ---
        self.report_frame = ttk.Frame(self.content_container)
        self.report_canvas = tk.Canvas(
            self.report_frame, bg="#cbd5e1", highlightthickness=0
        )
        self.report_scrollbar = ttk.Scrollbar(
            self.report_frame, orient="vertical", command=self.report_canvas.yview
        )
        self.report_inner = ttk.Frame(self.report_canvas)
        self.report_window_id = self.report_canvas.create_window(
            (0, 0), window=self.report_inner, anchor="n"
        )
        self.report_canvas.configure(yscrollcommand=self.report_scrollbar.set)
        self.report_canvas.pack(side="left", fill="both", expand=True)
        self.report_scrollbar.pack(side="right", fill="y")
        self.report_inner.bind(
            "<Configure>",
            lambda _e: self.report_canvas.configure(
                scrollregion=self.report_canvas.bbox("all")
            ),
        )
        self.report_canvas.bind(
            "<Configure>",
            lambda e: self.report_canvas.coords(
                self.report_window_id, e.width // 2, 0
            ),
        )

        self.cards_frame.pack(fill="both", expand=True)

    def upload_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Data File",
            filetypes=[("Excel & CSV Files", "*.xlsx *.xlsm *.csv"), ("All Files", "*.*")],
        )
        if not path:
            return
        self.load_file(path)

    def load_file(self, path: str) -> None:
        try:
            headers, rows = load_tabular_file(path)
        except Exception as exc:
            messagebox.showerror("Error Loading File", str(exc))
            return

        self.current_file = path
        self.headers = headers
        self.all_rows = rows

        # Collect and sort similar entries by Column A (Code)
        grouped: dict[str, list[list[str]]] = {}
        for row in rows:
            code = row[0].strip() if row else ""
            if not code:
                continue
            grouped.setdefault(code, []).append(row)

        self.grouped_users = grouped
        self.sorted_codes = sorted(grouped.keys(), key=natural_sort_key)

        self.file_label.config(text=os.path.basename(path))
        self.total_users_badge.config(text=f"Total Users: {len(self.sorted_codes)}")
        self.total_rows_badge.config(text=f"Total Rows: {len(self.all_rows)}")

        # Populate left user list
        self.user_tree.delete(*self.user_tree.get_children())
        for code in self.sorted_codes:
            self.user_tree.insert("", "end", iid=code, values=(code, len(self.grouped_users[code])))

        self._setup_data_columns()

        # Select first user automatically if available
        if self.sorted_codes:
            first_code = self.sorted_codes[0]
            self.user_tree.selection_set(first_code)
            self.display_user(first_code)
        else:
            self.display_rows([], "No valid user codes found in Column A.")

    def _setup_data_columns(self) -> None:
        self.data_tree.delete(*self.data_tree.get_children())
        col_ids = [f"c{i}" for i in range(len(self.headers))]
        self.data_tree["columns"] = col_ids
        for i, h in enumerate(self.headers):
            cid = col_ids[i]
            self.data_tree.heading(cid, text=h)
            width = 280 if "statement" in h.lower() else (160 if "competency" in h.lower() else 110)
            anchor = "w" if i < 3 else "center"
            self.data_tree.column(cid, width=width, minwidth=70, anchor=anchor)

    def on_user_select(self, _event=None) -> None:
        sel = self.user_tree.selection()
        if not sel:
            return
        code = sel[0]
        self.search_var.set(code)
        self.display_user(code)

    def search_code(self) -> None:
        query = self.search_var.get().strip()
        if not self.all_rows:
            messagebox.showinfo("No Data", "Please upload a data file first.")
            return
        if not query:
            self.show_all_data()
            return

        # Exact match first (case-insensitive)
        exact = [c for c in self.sorted_codes if c.lower() == query.lower()]
        if exact:
            code = exact[0]
            self.user_tree.selection_set(code)
            self.user_tree.see(code)
            self.display_user(code)
            return

        # Partial match fallback
        matches = [c for c in self.sorted_codes if query.lower() in c.lower()]
        if matches:
            matched_rows = []
            for c in matches:
                matched_rows.extend(self.grouped_users[c])
            self.display_rows(
                matched_rows,
                f"Search '{query}': matched {len(matches)} user(s), {len(matched_rows)} row(s)",
                user_codes=matches,
            )
        else:
            self.display_rows(
                [],
                f"No user found matching code '{query}' in Column A.",
                user_codes=[],
            )

    def show_all_data(self) -> None:
        if not self.all_rows:
            return
        self.user_tree.selection_remove(self.user_tree.selection())
        sorted_all = []
        for code in self.sorted_codes:
            sorted_all.extend(self.grouped_users[code])
        self.display_rows(
            sorted_all,
            f"Showing all {len(self.sorted_codes)} users ({len(sorted_all)} total rows, sorted by Code)",
            user_codes=self.sorted_codes,
        )

    def clear_search(self) -> None:
        self.search_var.set("")
        self.show_all_data()

    def display_user(self, code: str) -> None:
        rows = self.grouped_users.get(code, [])
        avg_parts = self._compute_numeric_averages(rows)
        avg_str = f" | Averages: {avg_parts}" if avg_parts else ""
        self.display_rows(
            rows,
            f"User Code: {code} — {len(rows)} entries{avg_str}",
            user_codes=[code],
        )

    def _compute_numeric_averages(self, rows: list[list[str]]) -> str:
        if not rows or len(self.headers) <= 3:
            return ""
        parts = []
        for col_idx in range(3, len(self.headers)):
            vals = []
            for r in rows:
                if col_idx < len(r) and r[col_idx]:
                    try:
                        vals.append(float(r[col_idx]))
                    except ValueError:
                        pass
            if vals:
                avg = sum(vals) / len(vals)
                parts.append(f"{self.headers[col_idx]}: {avg:.2f}")
        return ", ".join(parts)

    def _on_mousewheel(self, event) -> None:
        if self.view_mode == "cards":
            self.cards_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        elif self.view_mode == "report":
            self.report_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def toggle_view_mode(self) -> None:
        if self.view_mode == "cards":
            self._switch_to_mode("table")
        else:
            self._switch_to_mode("cards")

    def _switch_to_mode(self, mode: str) -> None:
        self.cards_frame.pack_forget()
        self.table_container.pack_forget()
        self.report_frame.pack_forget()
        self.view_mode = mode

        if mode == "table":
            self.table_container.pack(fill="both", expand=True)
            self.view_toggle_btn.config(text="Switch to Cards View")
        elif mode == "report":
            self.report_frame.pack(fill="both", expand=True)
            self.view_toggle_btn.config(text="Switch to Cards View")
        else:
            self.cards_frame.pack(fill="both", expand=True)
            self.view_toggle_btn.config(text="Switch to Table View")
            self._render_competency_cards(self.active_user_codes)

    def display_rows(
        self,
        rows: list[list[str]],
        summary: str,
        user_codes: list[str] | None = None,
    ) -> None:
        self.current_rows = rows
        if user_codes is not None:
            self.active_user_codes = user_codes
        self.summary_label.config(text=summary)
        self.data_tree.delete(*self.data_tree.get_children())
        for idx, row in enumerate(rows):
            tag = "even" if idx % 2 == 0 else "odd"
            self.data_tree.insert("", "end", values=row, tags=(tag,))
        self.data_tree.tag_configure("even", background="#ffffff")
        self.data_tree.tag_configure("odd", background="#f9fafb")
        has_rows = bool(rows)
        has_single_or_active = bool(self.active_user_codes)
        self.export_btn.config(state="normal" if has_rows else "disabled")
        self.report_btn.config(state="normal" if has_single_or_active else "disabled")
        self.pdf_btn.config(state="normal" if has_single_or_active else "disabled")
        self._set_detail_text("")

        if self.view_mode == "cards":
            self._render_competency_cards(self.active_user_codes)
        elif self.view_mode == "report":
            self._render_report_preview()

    def _get_rater_columns(self) -> list[tuple[str, int | None]]:
        """Return ordered (display_name, col_idx) pairs for the 7 rater categories plus any extras."""
        header_map: dict[str, int] = {}
        for idx in range(3, len(self.headers)):
            norm = " ".join(self.headers[idx].strip().lower().split())
            if norm not in header_map:
                header_map[norm] = idx

        raters: list[tuple[str, int | None]] = []
        used_indices: set[int] = set()
        for name in RATER_ORDER:
            norm = " ".join(name.lower().split())
            col_idx = header_map.get(norm)
            if col_idx is not None:
                used_indices.add(col_idx)
            raters.append((name, col_idx))

        for idx in range(3, len(self.headers)):
            if idx not in used_indices:
                raters.append((self.headers[idx].strip(), idx))
        return raters

    def _compute_competency_stats(
        self, comp_rows: list[list[str]], rater_cols: list[tuple[str, int | None]]
    ) -> tuple[list[float | None], float | None, float | None]:
        """Return (per_statement_avgs, total_avg_of_stmt_avgs, self_avg)."""
        stmt_avgs: list[float | None] = []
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
            stmt_avgs.append(sum(vals) / len(vals) if vals else None)

            if self_col_idx is not None and self_col_idx < len(cr) and cr[self_col_idx]:
                try:
                    self_scores.append(float(cr[self_col_idx]))
                except ValueError:
                    pass

        valid_stmt_avgs = [a for a in stmt_avgs if a is not None]
        total_avg = (
            sum(valid_stmt_avgs) / len(valid_stmt_avgs) if valid_stmt_avgs else None
        )
        self_avg = sum(self_scores) / len(self_scores) if self_scores else None
        return stmt_avgs, total_avg, self_avg

    def _render_competency_cards(self, user_codes: list[str]) -> None:
        for child in self.cards_inner.winfo_children():
            child.destroy()

        self.cards_canvas.yview_moveto(0)

        if not user_codes:
            tk.Label(
                self.cards_inner,
                text="No matching user data to display.",
                bg="#f4f6f9",
                fg="#6b7280",
                font=("Segoe UI", 10),
                pady=24,
            ).pack(fill="x")
            return

        rater_cols = self._get_rater_columns()
        show_user_banner = len(user_codes) > 1

        for code in user_codes:
            rows = self.grouped_users.get(code, [])
            if show_user_banner:
                banner = tk.Frame(self.cards_inner, bg="#1e293b", padx=12, pady=6)
                banner.pack(fill="x", pady=(10, 4))
                tk.Label(
                    banner,
                    text=f"User Code: {code}  ({len(rows)} entries)",
                    bg="#1e293b",
                    fg="#ffffff",
                    font=("Segoe UI", 10, "bold"),
                ).pack(side="left")

            # Group rows by competency name (normalized)
            by_comp: dict[str, list[list[str]]] = {}
            display_names: dict[str, str] = {}
            for r in rows:
                comp_raw = r[1].strip() if len(r) > 1 else "Uncategorized"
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

            for idx, comp_key in enumerate(ordered_keys, start=1):
                comp_rows = by_comp[comp_key]
                comp_title = display_names.get(comp_key, comp_key.title())
                header_bg = COMPETENCY_COLORS.get(comp_key, "#E5E7EB")

                stmt_avgs, total_avg, self_avg = self._compute_competency_stats(
                    comp_rows, rater_cols
                )
                total_avg_txt = f"{total_avg:.2f}" if total_avg is not None else "-"
                self_avg_txt = f"{self_avg:.2f}" if self_avg is not None else "-"

                std_info = STANDARD_BENCHMARKS.get(comp_key, {})
                std_stmt_list: list[float] = std_info.get("statements", [])
                std_comp_val: float | None = std_info.get("competency")
                std_comp_txt = f"{std_comp_val:.1f}" if std_comp_val is not None else "-"
                comp_diff_txt, comp_diff_fg, comp_diff_bg = format_diff(
                    total_avg, std_comp_val
                )

                card = tk.Frame(
                    self.cards_inner,
                    bg="#ffffff",
                    highlightbackground="#94a3b8",
                    highlightthickness=1,
                )
                card.pack(fill="x", pady=(0, 12))

                # Colored Competency Header
                card_hdr = tk.Frame(card, bg=header_bg, padx=12, pady=8)
                card_hdr.pack(fill="x")

                tk.Label(
                    card_hdr,
                    text=f"{idx}) {comp_title}",
                    bg=header_bg,
                    fg="#111827",
                    font=("Segoe UI", 11, "bold"),
                ).pack(side="left")

                hdr_right = tk.Frame(card_hdr, bg=header_bg)
                hdr_right.pack(side="right")

                tk.Label(
                    hdr_right,
                    text=(
                        f"{len(comp_rows)} Stmts  |  "
                        f"Self Avg: {self_avg_txt}  |  "
                        f"Total Avg: {total_avg_txt}  |  "
                        f"Std (All Except Self): {std_comp_txt}"
                    ),
                    bg=header_bg,
                    fg="#1f2937",
                    font=("Segoe UI", 9, "bold"),
                ).pack(side="left", padx=(0, 8))

                tk.Label(
                    hdr_right,
                    text=f"Diff: {comp_diff_txt}",
                    bg=comp_diff_bg,
                    fg=comp_diff_fg,
                    font=("Segoe UI", 9, "bold"),
                    padx=8,
                    pady=2,
                ).pack(side="left")

                # Competency Body containing Statement Sub-Cards
                body = tk.Frame(card, bg="#f8fafc", padx=10, pady=10)
                body.pack(fill="x")

                for s_idx, cr in enumerate(comp_rows, start=1):
                    stmt = cr[2] if len(cr) > 2 else ""
                    s_avg = stmt_avgs[s_idx - 1]
                    s_avg_txt = f"{s_avg:.2f}" if s_avg is not None else "-"
                    std_s_val = (
                        std_stmt_list[s_idx - 1]
                        if s_idx - 1 < len(std_stmt_list)
                        else None
                    )
                    std_s_txt = f"{std_s_val:.1f}" if std_s_val is not None else "-"
                    s_diff_txt, s_diff_fg, s_diff_bg = format_diff(s_avg, std_s_val)

                    sub_card = tk.Frame(
                        body,
                        bg="#ffffff",
                        highlightbackground="#cbd5e1",
                        highlightthickness=1,
                    )
                    sub_card.pack(fill="x", pady=(0, 8))

                    # Sub-Card Header: Statement text + Individual Avg + Standard + Diff
                    sub_hdr = tk.Frame(sub_card, bg="#ffffff", padx=10, pady=7)
                    sub_hdr.pack(fill="x")

                    tk.Label(
                        sub_hdr,
                        text=f"Statement {s_idx}:",
                        bg="#ffffff",
                        fg="#334155",
                        font=("Segoe UI", 9, "bold"),
                        anchor="nw",
                    ).pack(side="left", anchor="n", padx=(0, 6))

                    badges_box = tk.Frame(sub_hdr, bg="#ffffff")
                    badges_box.pack(side="right", anchor="n", padx=(8, 0))

                    tk.Label(
                        badges_box,
                        text=f"Stmt Avg: {s_avg_txt}",
                        bg="#e0f2fe",
                        fg="#0369a1",
                        font=("Segoe UI", 9, "bold"),
                        padx=7,
                        pady=3,
                    ).pack(side="left", padx=(0, 4))

                    tk.Label(
                        badges_box,
                        text=f"Std: {std_s_txt}",
                        bg="#f1f5f9",
                        fg="#334155",
                        font=("Segoe UI", 9, "bold"),
                        padx=7,
                        pady=3,
                    ).pack(side="left", padx=(0, 4))

                    tk.Label(
                        badges_box,
                        text=s_diff_txt,
                        bg=s_diff_bg,
                        fg=s_diff_fg,
                        font=("Segoe UI", 9, "bold"),
                        padx=7,
                        pady=3,
                    ).pack(side="left")

                    tk.Label(
                        sub_hdr,
                        text=stmt,
                        bg="#ffffff",
                        fg="#111827",
                        font=("Segoe UI", 9),
                        anchor="w",
                        justify="left",
                        wraplength=520,
                    ).pack(side="left", fill="x", expand=True)

                    # Sub-Card Rater Grid (1) Self ... 7) Sub Ordinates)
                    rater_grid = tk.Frame(sub_card, bg="#e2e8f0", padx=1, pady=1)
                    rater_grid.pack(fill="x", padx=10, pady=(0, 8))

                    for c_idx, (r_name, col_idx) in enumerate(rater_cols):
                        rater_grid.columnconfigure(c_idx, weight=1, uniform="raters")
                        tk.Label(
                            rater_grid,
                            text=r_name,
                            bg="#0f172a",
                            fg="#ffffff",
                            font=("Segoe UI", 8, "bold"),
                            wraplength=90,
                            justify="center",
                            padx=4,
                            pady=5,
                        ).grid(row=0, column=c_idx, sticky="nsew", padx=1, pady=(0, 1))

                        val = (
                            cr[col_idx]
                            if (col_idx is not None and col_idx < len(cr) and cr[col_idx])
                            else "-"
                        )
                        tk.Label(
                            rater_grid,
                            text=val,
                            bg="#ffffff",
                            fg="#111827" if val != "-" else "#94a3b8",
                            font=("Segoe UI", 10, "bold"),
                            anchor="center",
                            padx=4,
                            pady=6,
                        ).grid(row=1, column=c_idx, sticky="nsew", padx=1)

                # Competency Summary Footer
                footer = tk.Frame(card, bg="#f1f5f9", padx=12, pady=7)
                footer.pack(fill="x")

                tk.Label(
                    footer,
                    text=(
                        f"Total Avg (Stmt Avgs): {total_avg_txt}  vs  "
                        f"Standard (All Except Self): {std_comp_txt}"
                    ),
                    bg="#f1f5f9",
                    fg="#0f172a",
                    font=("Segoe UI", 9, "bold"),
                ).pack(side="left")

                tk.Label(
                    footer,
                    text=f"Comparison: {comp_diff_txt}",
                    bg=comp_diff_bg,
                    fg=comp_diff_fg,
                    font=("Segoe UI", 9, "bold"),
                    padx=8,
                    pady=2,
                ).pack(side="left", padx=(10, 0))

                tk.Label(
                    footer,
                    text=f"Average of Total Self Score: {self_avg_txt}",
                    bg="#f1f5f9",
                    fg="#1e40af",
                    font=("Segoe UI", 9, "bold"),
                ).pack(side="right")

    def on_row_select(self, _event=None) -> None:
        sel = self.data_tree.selection()
        if not sel:
            return
        vals = self.data_tree.item(sel[0], "values")
        lines = [f"{h}: {v}" for h, v in zip(self.headers, vals) if str(v).strip()]
        self._set_detail_text("  |  ".join(lines))

    def _set_detail_text(self, text: str) -> None:
        self.detail_text.config(state="normal")
        self.detail_text.delete("1.0", "end")
        self.detail_text.insert("1.0", text)
        self.detail_text.config(state="disabled")

    def export_displayed(self) -> None:
        if not self.current_rows:
            return
        save_path = filedialog.asksaveasfilename(
            title="Export Displayed Data",
            defaultextension=".csv",
            filetypes=[("CSV File", "*.csv")],
        )
        if not save_path:
            return
        with open(save_path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(self.headers)
            writer.writerows(self.current_rows)
        messagebox.showinfo("Export Complete", f"Saved {len(self.current_rows)} row(s) to:\n{save_path}")

    def _get_target_report_code(self) -> str | None:
        if self.active_user_codes:
            return self.active_user_codes[0]
        if self.sorted_codes:
            return self.sorted_codes[0]
        return None

    def _build_report_payload(self, code: str) -> tuple[list[dict], list[tuple[str, float | None]]]:
        rows = self.grouped_users.get(code, [])
        rater_cols = self._get_rater_columns()

        by_comp: dict[str, list[list[str]]] = {}
        display_names: dict[str, str] = {}
        for r in rows:
            comp_raw = r[1].strip() if len(r) > 1 else "Uncategorized"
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
            std_info = STANDARD_BENCHMARKS.get(comp_key, {})
            std_stmts: list[float] = std_info.get("statements", [])
            std_comp: float | None = std_info.get("competency")

            stmt_avgs, total_avg, self_avg = self._compute_competency_stats(
                comp_rows, rater_cols
            )

            statements_data = []
            for s_idx, cr in enumerate(comp_rows):
                s_val: float | None = None
                if self_col_idx is not None and self_col_idx < len(cr) and cr[self_col_idx]:
                    try:
                        s_val = float(cr[self_col_idx])
                    except ValueError:
                        pass

                lowest_name = ""
                lowest_score: float | None = None
                for r_name, c_idx in rater_cols:
                    if c_idx is not None and c_idx < len(cr) and cr[c_idx]:
                        try:
                            val = float(cr[c_idx])
                            if lowest_score is None or val < lowest_score:
                                lowest_score = val
                                lowest_name = f"{r_name} ({val:.0f})"
                        except ValueError:
                            pass

                statements_data.append(
                    {
                        "text": cr[2] if len(cr) > 2 else "",
                        "self": s_val,
                        "avg": stmt_avgs[s_idx],
                        "std": std_stmts[s_idx] if s_idx < len(std_stmts) else None,
                        "lowest_rater": lowest_name,
                    }
                )

            comp_stats.append(
                {
                    "name": comp_title,
                    "color": COMPETENCY_COLORS.get(comp_key, "#E5E7EB"),
                    "total_avg": total_avg,
                    "self_avg": self_avg,
                    "std_comp": std_comp,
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

    def preview_360_report(self) -> None:
        code = self._get_target_report_code()
        if not code:
            messagebox.showinfo("No User", "Please upload data and select a user first.")
            return
        self._switch_to_mode("report")
        self._render_report_preview()

    def _render_report_preview(self) -> None:
        for child in self.report_inner.winfo_children():
            child.destroy()
        self._report_photo_refs.clear()
        self.report_canvas.yview_moveto(0)

        code = self._get_target_report_code()
        if not code:
            return

        comp_stats, rater_avgs = self._build_report_payload(code)
        pages = build_360_report_pages(code, comp_stats, rater_avgs)

        preview_w = 780
        for p_idx, page in enumerate(pages, start=1):
            ratio = preview_w / page.width
            preview_h = int(page.height * ratio)
            resized = page.resize((preview_w, preview_h), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(resized)
            self._report_photo_refs.append(photo)

            lbl = tk.Label(
                self.report_inner,
                image=photo,
                bg="#ffffff",
                relief="solid",
                borderwidth=1,
            )
            lbl.pack(pady=(12 if p_idx == 1 else 6, 12), padx=12)

    def download_360_report_pdf(self) -> None:
        code = self._get_target_report_code()
        if not code:
            messagebox.showinfo("No User", "Please upload data and select a user first.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save 360° Report as PDF",
            initialfile=f"360_Report_User_{code}.pdf",
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")],
        )
        if not save_path:
            return

        comp_stats, rater_avgs = self._build_report_payload(code)
        pages = build_360_report_pages(code, comp_stats, rater_avgs)
        save_360_report_pdf(pages, save_path)
        messagebox.showinfo(
            "PDF Report Saved",
            f"360° Feedback Report for User {code} ({len(pages)} pages) saved to:\n{save_path}",
        )


def main() -> None:
    root = tk.Tk()
    app = UserDataExplorerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
