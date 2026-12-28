# 360° User Profiler — Web App (`web-vercel`)

A **web application and Python serverless API** for analyzing 360-degree feedback spreadsheets (`.xlsx`, `.xlsm`, `.csv`) in the browser and generating **13-page PDF** and **editable Word (`.docx`)** reports, deployed on **Vercel**.

- **Live Web App:** https://360-user-profiler.vercel.app
- **Parent Repository:** https://github.com/Pranavsingal/360-user-profiler
- **Desktop Version:** [local-desktop/README.md](../local-desktop/README.md)

---

## Features

- **Zero-Build Frontend (`public/index.html`):**
  - Drag-and-drop or file-picker upload for `.xlsx`, `.xlsm`, and `.csv` files (plus optional Sheet 2 CSV).
  - One-click **Load Sample Data** using `sample_data.csv` and `sample_data_sheet2.csv`.
  - Sidebar user filter, Rater Category average strip, Sheet 2 rater counts strip, combined **Competency Card**, and **Raw Data** table view.
  - Month & Year selector for the report cover page.
  - Instant **Preview PDF**, **Download 360° PDF**, and **Download Word (.docx)** buttons.
- **Python Serverless Backend (`api/index.py`):**
  - `GET /api/analyze?sample=1` — Loads and analyzes the built-in sample dataset.
  - `POST /api/analyze` — Parses base64-encoded `.xlsx`/`.xlsm`/`.csv` uploads via `profiler_core.py`.
  - `POST /api/report` — Renders the 13-page A4 PDF (`report_pdf.py`) or editable Word `.docx` (`report_docx.py`) in memory.

---

## Folder Contents

```text
web-vercel/
├── README.md
├── api/
│   └── index.py               # Vercel Python serverless entrypoint
├── public/
│   └── index.html             # Static web UI
├── profiler_core.py           # Shared XLSX/CSV parsing & scoring logic
├── report_pdf.py              # 13-page A4 PDF renderer
├── report_docx.py             # 13-page editable Word (.docx) renderer
├── logo_assets.py             # Embedded base64 company logos
├── sample_data.csv            # Built-in Sheet 1 sample dataset
├── sample_data_sheet2.csv     # Built-in Sheet 2 rater counts
├── pyproject.toml             # Dependencies (pillow, python-docx) & entrypoint
└── vercel.json                # /api/* rewrites & function bundling config
```

---

## Running Locally

```bash
cd web-vercel
pip install pillow python-docx
vercel dev
```

Open `http://localhost:3000` in your browser.

---

## Deploying to Vercel

1. Push the repository to GitHub (`Pranavsingal/360-user-profiler`).
2. In the Vercel Dashboard, import the repository and set **Root Directory** to `web-vercel`.
3. Deploy — Vercel reads `pyproject.toml` (`entrypoint = "api.index:handler"`), installs `pillow` and `python-docx`, serves `public/index.html`, and routes `/api/*` requests to `api/index.py`.
