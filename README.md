# 360° User Profiler

A **360-degree feedback analyzer and 13-page PDF & Word (`.docx`) report generator** organized as two ready-to-run projects in one repository:

1. **`web-vercel/`** — A **web application + Python serverless API** deployed globally on **Vercel** (generates full 13-page **PDF** and editable **Word `.docx`** reports).
2. **`local-desktop/`** — A standalone **Python Tkinter desktop application** for offline Windows/desktop use.

- **Live Web App:** https://360-user-profiler.vercel.app
- **GitHub Repository:** https://github.com/Pranavsingal/360-user-profiler

---

## What the Software Does

360° User Profiler ingests raw 360-degree feedback spreadsheets (`.xlsx`, `.xlsm`, or `.csv`) without requiring `openpyxl` or external Excel drivers, groups feedback rows by participant code, and turns them into interactive competency insights and executive-ready **13-page PDF** and **editable Word (`.docx`)** reports:

- **Zero-dependency Excel Parsing:** Reads `.xlsx` / `.xlsm` XML worksheets directly via Python's standard `zipfile` and `xml.etree.ElementTree` modules (including Sheet 1 competency scores and Sheet 2 rater counts), plus `.csv` support.
- **Combined Competency Analysis:** Evaluates competencies (*Result Orientation*, *Accountability & Team Orientation*, *Problem Solving*, *Innovation & Creativity*, *Decision Making*, *Digital Fluency*) across *Self*, *Reporting Manager*, *Manager of Manager*, *Peers*, and *Direct Reportees*.
- **13-Page A4 Report (`report_pdf.py` & `report_docx.py`):**
  - **Page 1 — Cover Page:** Participant name and user-selected Month & Year, framed with company logos and outer border.
  - **Page 2 — Your 360 Degree Results:** Sheet 2 **Response Rate** table and **Rating Scale Used** reference table.
  - **Page 3 — Overall Element Wise Scorecard:** Competency average score table + vertical bar chart.
  - **Page 4 — Overall Competency Wise Scorecard:** Full 5-rater score table + 5-series Spider/Radar chart.
  - **Page 5 — All Except Self Scorecard:** *Self* vs. *All Except Self* table + horizontal grouped bar chart.
  - **Pages 6–8 — Detailed Review:** Per-competency 6-column table and horizontal bar chart (2 competencies per page).
  - **Page 9 — Top Strengths and Development Areas:** Color-coded 5-tier matrix + *Analysis of the Above Results:* section for manual notes.
  - **Pages 10–11 — Individual Development Plan:** 3 structured IDP templates (2 on Page 10, 1 on Page 11).
  - **Page 12 — Notes:** Blank lined/bordered page for manual review notes.
  - **Page 13 — Self-Learning Repository:** Editable 2-column *Competency* / *Learning Material* table.

---

## Repository Structure

```text
360-user-profiler/
├── README.md                  # Project overview, report structure, and local setup guide
├── .gitignore
├── assets/                    # Preview screenshots
├── local-desktop/             # Project 1: Offline Tkinter Desktop GUI
│   ├── README.md
│   ├── user_data_gui.py
│   ├── report_pdf.py
│   ├── requirements.txt
│   └── sample_data.csv
└── web-vercel/                # Project 2: Web App + Vercel Python API
    ├── README.md
    ├── api/
    │   └── index.py           # Serverless endpoints (/api/analyze, /api/report)
    ├── public/
    │   └── index.html         # Web dashboard (PDF & Word export)
    ├── profiler_core.py       # Shared XLSX/CSV parsing & scoring logic
    ├── report_pdf.py          # 13-page A4 PDF renderer
    ├── report_docx.py         # 13-page editable Word (.docx) renderer
    ├── logo_assets.py         # Embedded base64 company logos
    ├── sample_data.csv        # Built-in Sheet 1 sample dataset
    ├── sample_data_sheet2.csv # Built-in Sheet 2 rater counts
    ├── pyproject.toml         # Dependencies & Vercel Python entrypoint
    └── vercel.json            # API rewrites & function bundling config
```

---

## How to Run Locally

### Prerequisites
- **Python 3.11+** installed and on your `PATH`.

### Option 1: Run the Web App Locally (`web-vercel/`)

1. **Clone the repository** and enter `web-vercel/`:
   ```bash
   git clone https://github.com/Pranavsingal/360-user-profiler.git
   cd "360-user-profiler/web-vercel"
   ```
2. **Install Python dependencies:**
   ```bash
   pip install pillow python-docx
   ```
3. **Start the local dev server** using the Vercel CLI:
   ```bash
   npm i -g vercel
   vercel dev
   ```
   Open the local URL printed in the terminal (usually `http://localhost:3000`).
   From there you can click **Load Sample Data** or upload your `.xlsx`/`.csv` file, choose **Month & Year**, and click **Preview PDF**, **Download 360° PDF**, or **Download Word (.docx)**.

### Option 2: Run the Offline Desktop App (`local-desktop/`)

1. Enter `local-desktop/` and install dependencies:
   ```bash
   cd "360-user-profiler/local-desktop"
   pip install -r requirements.txt
   python user_data_gui.py
   ```
2. Click **Upload .xlsx / .csv** (or test with `sample_data.csv`), select a user code, inspect **Competency Cards**, or click **Export 360° PDF**.

---

## Input Data Format

### Sheet 1 (Competency Scores)
Expected columns:
`Code` | `Name` | `Competency Name` | `Self` | `Reporting Manager` | `Manager of Manager` | `Peers` | `Direct Reportee`

### Sheet 2 (Response Rate / Rater Counts)
Optional second worksheet in `.xlsx` (or separate CSV upload in the web app) containing `Code` and rater counts (`Self`, `Reporting Manager`, `Manager of Manager`, `Peers`, `Direct Reportees`) used to populate Page 2.
