# 360° User Profiler

A **360-degree feedback analyzer and multi-page PDF report generator** organized as two ready-to-run projects in one repository:

1. **`local-desktop/`** — A standalone **Python Tkinter desktop application** for offline Windows/desktop use.
2. **`web-vercel/`** — A **web application + Python serverless API** deployed globally on **Vercel**.

- **Live Web App:** https://360-user-profiler.vercel.app
- **GitHub Repository:** https://github.com/Pranavsingal/360-user-profiler

---

## What the Software Does

360° User Profiler ingests raw 360-degree feedback spreadsheets (`.xlsx`, `.xlsm`, or `.csv`) without requiring `openpyxl` or external Excel drivers, groups feedback rows by participant code, and turns them into actionable competency insights and executive-ready PDF reports:

- **Zero-dependency Excel Parsing:** Reads `.xlsx` / `.xlsm` XML worksheets directly via Python's standard `zipfile` and `xml.etree.ElementTree` modules (with automatic temp-copy fallback if a workbook is locked by Excel), plus `.csv` support.
- **Competency & Benchmark Analysis:** Evaluates 6 core competencies (*Result Orientation*, *Accountability & Team Orientation*, *Problem Solving*, *Innovation & Creativity*, *Decision Making*, *Digital Fluency*) against standard benchmarks and highlights **Above**, **On Par**, or **Below** status.
- **7-Category Rater Breakdown:** Aggregates scores across *Self*, *Reporting Manager*, *Manager of Manager*, *Department Head*, *Peers*, *External*, and *Sub Ordinates*, and flags the lowest rater per statement.
- **3-Page A4 PDF Report (`report_pdf.py`):**
  - **Page 1 — Executive Summary & Visuals:** KPI cards, 360° Competency Radar Chart, Rater Category Breakdown, Grouped Bar Chart, and Competency Score Summary table.
  - **Page 2 — Gap & Statement Analysis:** Diverging Gap-vs-Standard chart, Self vs. Others Perception Dumbbell chart, and statement-by-statement score table.
  - **Page 3 — Areas for Improvement:** Prioritized list of competencies and statements below benchmark, perception-gap callouts, and key strengths.

---

## Report Previews

| Page 1: Executive Summary & Charts | Page 2: Gap & Statement Analysis | Page 3: Improvement Plan |
| :---: | :---: | :---: |
| ![Page 1 Executive Summary](assets/report-page-1.png) | ![Page 2 Statement Analysis](assets/report-page-2.png) | ![Page 3 Improvement Plan](assets/report-page-3.png) |

---

## Repository Structure

```text
360-user-profiler/
├── README.md                  # Project overview, previews, and setup guide
├── .gitignore
├── assets/                    # Report preview images used in README
│   ├── report-page-1.png
│   ├── report-page-2.png
│   └── report-page-3.png
├── local-desktop/             # Project 1: Local Tkinter Desktop GUI
│   ├── user_data_gui.py
│   ├── report_pdf.py
│   ├── requirements.txt
│   └── sample_data.csv
└── web-vercel/                # Project 2: Global Web App + Vercel Python API
    ├── api/
    │   └── index.py           # Serverless endpoints (/api/analyze, /api/report)
    ├── public/
    │   └── index.html         # Responsive web dashboard
    ├── profiler_core.py       # Shared XLSX/CSV parsing & scoring logic
    ├── report_pdf.py          # Cross-platform A4 PDF renderer
    ├── sample_data.csv        # Built-in sample dataset
    ├── pyproject.toml         # Vercel Python entrypoint config
    ├── requirements.txt
    └── vercel.json            # API rewrites & function bundling config
```

---

## 1. Running the Local Desktop App (`local-desktop/`)

Best for offline analysis, browsing large local Excel files, and previewing/exporting PDFs directly on your machine.

```bash
cd local-desktop
pip install -r requirements.txt
python user_data_gui.py
```

1. Click **Upload .xlsx / .csv** (try `local-desktop/sample_data.csv`).
2. Select a user code from the left sidebar or search by code.
3. Switch between **Raw Data**, **Competency Cards**, and **360° Report Preview**, or click **Export 360° PDF**.

---

## 2. Running & Deploying the Web App (`web-vercel/`)

The web version provides drag-and-drop `.xlsx`/`.csv` upload, one-click **Load Sample Data**, interactive competency cards, and instant browser PDF preview/download.

### Deploy to Vercel from GitHub
1. Import `Pranavsingal/360-user-profiler` in the Vercel Dashboard.
2. Set **Root Directory** to `web-vercel`.
3. Deploy — Vercel automatically detects `pyproject.toml` (`api.index:handler`), installs `pillow`, serves `public/index.html`, and routes `/api/*` to `api/index.py`.

### Input Data Format
Expected columns in the first worksheet (or CSV):
1. **Column A:** `Code` (Participant ID)
2. **Column B:** `Competency Name`
3. **Column C:** `Statement`
4. **Columns D+:** Rater scores (`Self`, `Reporting Manager`, `Manager of Manager`, `Department Head`, `Peers`, `External`, `Sub Ordinates`)
