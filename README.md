<div align="center">

# 🎬 YT Shorts Tool

**Fetch, filter, export and download YouTube Shorts — from your browser or the terminal.**

A local-first toolkit that pulls every short from any YouTube channel into a searchable
Excel sheet, then lets you bulk-download them in your choice of quality — all powered by
`yt-dlp`, served by FastAPI, with zero cloud dependencies.

</div>

---

## 🧰 Tech Stack

<div align="center">

**Runtime & Backend**

![Python](https://img.shields.io/badge/Python-3.11-3776AB?style=for-the-badge&logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-0.128-009688?style=for-the-badge&logo=fastapi&logoColor=white)
![Uvicorn](https://img.shields.io/badge/Uvicorn-0.34-499848?style=for-the-badge)
![pydantic](https://img.shields.io/badge/pydantic-2.12-306998?style=for-the-badge)

**Media & Data**

![yt-dlp](https://img.shields.io/badge/yt--dlp-2026.3.17-red?style=for-the-badge)
![openpyxl](https://img.shields.io/badge/openpyxl-3.1-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![ffmpeg](https://img.shields.io/badge/ffmpeg-required-007808?style=for-the-badge&logo=ffmpeg&logoColor=white)

**Frontend**

![HTML5](https://img.shields.io/badge/HTML5-E34F26?style=for-the-badge&logo=html5&logoColor=white)
![CSS3](https://img.shields.io/badge/CSS3-1572B6?style=for-the-badge&logo=css3&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?style=for-the-badge&logo=javascript&logoColor=black)

**Platform**

![Windows](https://img.shields.io/badge/Windows-11-0078D6?style=for-the-badge&logo=windows&logoColor=white)

</div>

| Tech | Version | Used for |
|------|---------|----------|
| [Python](https://www.python.org/) | 3.11 | Application runtime |
| [FastAPI](https://fastapi.tiangolo.com/) | 0.128 | REST API + static file serving |
| [Uvicorn](https://www.uvicorn.org/) | 0.34 | ASGI web server |
| [pydantic](https://docs.pydantic.dev/) | 2.12 | Request validation & typing |
| [yt-dlp](https://github.com/yt-dlp/yt-dlp) | 2026.03 | Video metadata & downloads |
| [openpyxl](https://openpyxl.readthedocs.io/) | 3.1 | Excel (`.xlsx`) read/write |
| [ffmpeg](https://ffmpeg.org/) | — | Audio/video stream merging |
| HTML5 / CSS3 / JavaScript | — | Single-page frontend (`static/index.html`) |

---

## ✨ Features

- **🌐 Dual interface** — full-featured web UI *and* a terminal CLI sharing the same core.
- **📥 Fetch all shorts** from any YouTube channel with one click.
- **🔎 Filter & sort** by keyword, minimum views, views or title, ascending/descending.
- **📊 Smart Excel export** — new videos are appended to a per-channel workbook, deduplicated by URL, with continuous row numbering.
- **⬇️ Bulk downloads** with quality selection: **Best · 1080p · 720p · 480p · Video only**.
- **🎧 Single-file output** — 1080p/720p/480p downloads are **merged into one MP4** (video + audio combined), with an automatic fallback if ffmpeg is missing.
- **🖼️ Thumbnails** — optionally save each video's cover image alongside the download.
- **⏱️ Live progress & true cancel** — real-time progress bar; cancelling actually kills the running download process.
- **📤 CSV / JSON / XLSX export** of any channel's data.
- **🎨 Polished UI** — dark/light theme, sortable columns, client-side selection helpers.

---

## 🏗️ Architecture

```mermaid
flowchart LR
    A[🌐 Browser UI<br/><code>static/index.html</code>] -->|REST API| B[FastAPI Server<br/><code>server.py</code>]
    C[💻 CLI<br/><code>ytshorts_tool.py</code>] --> D[Shared Core<br/><code>core.py</code>]
    B --> D
    D --> E[🔧 yt-dlp]
    E --> F[▶️ YouTube]
    D --> G[📊 <code>excel_files/*.xlsx</code>]
    E --> H[📁 <code>downloads/*/</code>]
    F --> E
```

`core.py` holds the shared logic — URL-based Excel deduplication, continuous numbering,
and channel-name sanitization — used by both the CLI and the web server so they can never drift apart.

---

## 📁 Project Structure

```
.
├── server.py            # FastAPI web server & REST API
├── ytshorts_tool.py     # CLI version of the tool
├── core.py              # Shared helpers (Excel dedup, sanitization)
├── requirements.txt     # Python dependencies
├── static/
│   └── index.html       # Single-page frontend
├── excel_files/         # Generated — one .xlsx per channel
└── downloads/           # Generated — downloaded videos per channel
```

---

## 🚀 Getting Started

### Prerequisites

- **Python 3.11+**
- **[ffmpeg](https://ffmpeg.org/download.html)** — recommended. Required to merge 1080p/720p/480p downloads into a single MP4 (falls back to lower-resolution combined files if absent).

### Installation

```bash
# 1. Install Python dependencies
pip install -r requirements.txt

# 2. Verify yt-dlp and ffmpeg are available
yt-dlp --version
ffmpeg -version
```

### 🖥️ Run the Web App

```bash
python server.py
```

Then open **http://127.0.0.1:8000** in your browser:

1. Paste a channel URL (e.g. `https://www.youtube.com/@MrBeast`) → **Fetch All Shorts**.
2. Filter / sort the results, tick the ones you want.
3. Pick a quality → **Download Selected**, and watch the progress bar.
4. Export the full list as **Excel / CSV / JSON** anytime.

### 💻 Run the CLI

```bash
# Fetch shorts and save them to Excel
python ytshorts_tool.py https://www.youtube.com/@MrBeast

# Fetch, save, and download everything
python ytshorts_tool.py https://www.youtube.com/@MrBeast --download

# Skip the interactive "download?" prompt
python ytshorts_tool.py https://www.youtube.com/@MrBeast --no-input
```

---

## 🛠️ API Reference

| Method | Endpoint | Description |
|--------|----------|-------------|
| `GET` | `/api/fetch?url=&keyword=&min_views=&sort_by=&sort_order=` | Fetch all shorts, apply filters, append new ones to Excel |
| `POST` | `/api/download` | Start a download — body: `{urls[], channel, quality, thumbnails}` |
| `POST` | `/api/download/cancel` | Cancel the active download (kills the running process) |
| `GET` | `/api/progress` | Download progress: `{status, total, done, current, errors}` |
| `GET` | `/api/export/csv?url=` | Channel data as CSV |
| `GET` | `/api/export/json?url=` | Channel data as JSON |
| `GET` | `/api/excel/{channel}` | Download the channel's `.xlsx` workbook |
| `GET` | `/` | Frontend UI |

### Download quality options

| Option | Format selector | Output |
|--------|-----------------|--------|
| Best | `best` | Single combined best-quality file |
| 1080p | `bestvideo[height<=1080][ext=mp4]+bestaudio[ext=m4a]` | **One merged MP4** (video + audio) |
| 720p | `bestvideo[height<=720][ext=mp4]+bestaudio[ext=m4a]` | **One merged MP4** (video + audio) |
| 480p | `bestvideo[height<=480][ext=mp4]+bestaudio[ext=m4a]` | **One merged MP4** (video + audio) |
| Video only | `bestvideo+bestaudio/best` | Merged MP4 (falls back to `best` without ffmpeg) |

---

## 📦 Outputs

| Directory | Contents |
|-----------|----------|
| `excel_files/` | `{channel}_shorts.xlsx` — columns: `#`, `Title`, `URL`, `Views`, `Fetched On` |
| `downloads/{channel}/` | `Part{n}_{title}_{id}.mp4` — one numbered file per video |

---

## 📝 Notes

- **Local-first**: everything runs on your machine; no accounts, no cloud services, no API keys.
- **Dedup by URL**: re-fetching a channel never duplicates videos already in the workbook.
- **Single download at a time**: starting a new download while one is running returns a `409` — cancel the current one first.
- Failed merges are cleaned up automatically, and any yt-dlp error is surfaced in the progress panel.

---

<div align="center">

*Powered by [yt-dlp](https://github.com/yt-dlp/yt-dlp) · [FastAPI](https://fastapi.tiangolo.com/) · [openpyxl](https://openpyxl.readthedocs.io/)*

</div>
