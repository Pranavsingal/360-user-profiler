# 360° User Profiler — Local Desktop App (`local-desktop`)

A standalone **Python Tkinter desktop application** for analyzing 360-degree feedback spreadsheets (`.xlsx`, `.xlsm`, `.csv`) offline and exporting 3-page A4 PDF reports.

- **Parent Repository:** https://github.com/Pranavsingal/360-user-profiler
- **Web Version:** [web-vercel/README.md](../web-vercel/README.md)

---

## Features

- **Offline Excel & CSV Parsing:** Reads `.xlsx` and `.xlsm` worksheets using Python's built-in `zipfile` + `xml.etree.ElementTree` (no `openpyxl` required), including automatic temp-copy handling when a workbook is open in Excel.
- **Interactive Desktop UI (`user_data_gui.py`):**
  - Sidebar user list with natural code sorting and instant search/filter.
  - **Raw Data** table view.
  - **Competency Cards** view comparing Self vs. Overall Average vs. Standard Benchmark with `▲ Above`, `● On Par`, and `▼ Below` indicators, plus lowest-rater highlights per statement.
  - **In-App 360° Report Preview** and one-click **Export 360° PDF**.
- **3-Page A4 PDF Report (`report_pdf.py`):**
  - **Page 1:** KPI cards, 360° Competency Radar Chart, Rater Breakdown Bar Chart, Grouped Bar Chart, and Competency Score Summary table.
  - **Page 2:** Diverging Gap-vs-Standard chart, Self vs. Others Perception Dumbbell chart, and statement-by-statement score comparison.
  - **Page 3:** Prioritized Areas for Improvement, perception-gap callouts, and key strengths.

---

## Report Previews

| Page 1: Executive Summary & Charts | Page 2: Gap & Statement Analysis | Page 3: Improvement Plan |
| :---: | :---: | :---: |
| ![Page 1 Executive Summary](../assets/report-page-1.png) | ![Page 2 Statement Analysis](../assets/report-page-2.png) | ![Page 3 Improvement Plan](../assets/report-page-3.png) |

---

## Folder Contents

```text
local-desktop/
├── README.md
├── user_data_gui.py   # Tkinter GUI application
├── report_pdf.py      # 3-page A4 PDF report renderer
├── requirements.txt   # pillow>=10.0.0
└── sample_data.csv    # Sample 360° feedback dataset
```

---

## Setup & Run Locally

### Prerequisites
- Python 3.10+ (with `tkinter` included, standard on Windows/macOS Python installers)

### Steps
```bash
cd local-desktop
pip install -r requirements.txt
python user_data_gui.py
```

1. Click **Upload Data (.xlsx / .csv)** and select `sample_data.csv` (or your own feedback sheet).
2. Click any user code in the left sidebar to inspect their scores.
3. Switch to **Competency Cards** or **360° Report Preview**, or click **Export 360° PDF** to save the report.
