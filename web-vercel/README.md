# 360° User Profiler — Global Web App (`web-vercel`)

A **web application and Python serverless API** for analyzing 360-degree feedback spreadsheets (`.xlsx`, `.xlsm`, `.csv`) in the browser and generating downloadable/previewable 3-page A4 PDF reports, deployed on **Vercel**.

- **Live Web App:** https://360-user-profiler.vercel.app
- **Parent Repository:** https://github.com/Pranavsingal/360-user-profiler
- **Desktop Version:** [local-desktop/README.md](../local-desktop/README.md)

---

## Features

- **Zero-Build Frontend (`public/index.html`):**
  - Drag-and-drop or file-picker upload for `.xlsx`, `.xlsm`, and `.csv` files.
  - One-click **Load Sample Data** using the built-in `sample_data.csv` dataset.
  - Sidebar user filter, Rater Category average strip, **Competency Cards** with `▲ Above` / `● On Par` / `▼ Below` benchmark badges, and **Raw Data** table view.
  - Instant **Preview PDF** (opens inline in browser) and **Download 360° PDF**.
- **Python Serverless Backend (`api/index.py`):**
  - `GET /api/analyze?sample=1` — Loads and analyzes the built-in sample dataset.
  - `POST /api/analyze` — Parses base64-encoded `.xlsx`/`.xlsm`/`.csv` uploads via `profiler_core.py`.
  - `POST /api/report` — Renders the 3-page A4 PDF in memory via `report_pdf.py` (`render_360_report_pdf_bytes`) with cross-platform font fallbacks.

---

## Report Previews

| Page 1: Executive Summary & Charts | Page 2: Gap & Statement Analysis | Page 3: Improvement Plan |
| :---: | :---: | :---: |
| ![Page 1 Executive Summary](../assets/report-page-1.png) | ![Page 2 Statement Analysis](../assets/report-page-2.png) | ![Page 3 Improvement Plan](../assets/report-page-3.png) |

---

## Folder Contents

```text
web-vercel/
├── README.md
├── api/
│   └── index.py         # Vercel Python serverless entrypoint
├── public/
│   └── index.html       # Static web UI
├── profiler_core.py     # Shared XLSX/CSV parsing & scoring logic
├── report_pdf.py        # Cross-platform A4 PDF renderer
├── sample_data.csv      # Built-in sample dataset
├── pyproject.toml       # Vercel Python entrypoint ([tool.vercel])
├── requirements.txt     # pillow>=10.0.0
└── vercel.json          # /api/* rewrites & function bundling config
```

---

## Deploying to Vercel

1. Push the repository to GitHub (`Pranavsingal/360-user-profiler`).
2. In the Vercel Dashboard, import the repository and set **Root Directory** to `web-vercel`.
3. Deploy — Vercel automatically reads `pyproject.toml` (`entrypoint = "api.index:handler"`), installs `pillow>=10.0.0`, serves `public/index.html`, and routes `/api/*` requests to `api/index.py`.
