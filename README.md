# Qilvestoir

<p align="center"><img src="assets/brand/png/logo-stacked.png" width="260" alt="Qilvestoir: a pine circle badge with a mint inner ring and a Q drawn as a pen nib, above the Qilvestoir wordmark"></p>

*Never leaves the room.*

A free, offline document studio with a polished drag-and-drop browser page. Lay any file on the desk and pick what it should become — PDFs, documents, spreadsheets, images, video, audio, subtitles, e-books, QR codes — everything is transcribed on your own machine.

[![CI](https://github.com/ffrizzyy/qilvestoir/actions/workflows/ci.yml/badge.svg)](https://github.com/ffrizzyy/qilvestoir/actions/workflows/ci.yml)
[![Package](https://github.com/ffrizzyy/qilvestoir/actions/workflows/package.yml/badge.svg)](https://github.com/ffrizzyy/qilvestoir/actions/workflows/package.yml)
[![Release](https://img.shields.io/github/v/release/ffrizzyy/qilvestoir)](https://github.com/ffrizzyy/qilvestoir/releases)
![Python](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12-0E2B22?logo=python&logoColor=4FD6A0)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux%20%7C%20Docker-176B53)
![License](https://img.shields.io/badge/license-MIT-0E2B22)

- **Private by default** — no account, no API keys, no telemetry. The server makes no external requests; the only optional network call is to your own Ollama instance.
- **Drop any file, pick any format** — the home page reads what you drop and offers every sensible output: Word, Excel, PowerPoint, PDF, images, text, data, subtitles, audio or video.
- **50 tools, one page** — a drop box and five color-coded groups (Convert, Edit, Compress, Combine, Protect), search, a focused view per tool, pale-paper light and pine dark themes, and an editable preview before you download.
- **Honest output** — every conversion reports the method it used and what to double-check.

## Contents

- [Features](#features)
- [Docker deployment](#docker-deployment)
- [Quick start (without Docker)](#quick-start-without-docker)
- [How it works](#how-it-works)
- [API](#api)
- [Tests](#tests)
- [Privacy](#privacy)
- [Troubleshooting](#troubleshooting)
- [Project structure](#project-structure)
- [Brand](#brand)
- [Contributing](#contributing)
- [License](#license)

---

## Features

**Drop any file** on the home page and pick from what it can become. Below it are **50 tools** in five groups:

| Group | Tools |
| --- | --- |
| **Convert** (9) | PDF to Any (Word, Excel, PowerPoint, image or text); Any to PDF; Image to Any (including HEIC, AVIF, WebP in; ICO out; table to Excel); Video to Any (video, GIF, pictures, audio); Audio to Any; Data to Any (CSV, TSV, Excel, JSON, XML); Subtitles to Any (SRT, VTT); Text to QR. |
| **Edit** (16) | Split, extract, delete, reorder, rotate, crop and number PDFs; resize, crop and rotate pictures; trim, rotate, speed up and mute video; trim audio and change its volume. |
| **Compress** (8) | Make PDF, picture, video, audio, GIF, Word, PowerPoint and Excel files smaller; PDFs, pictures and videos can be held under a size in MB. Make or open ZIP and 7z archives, with an optional password. |
| **Combine** (5) | Merge PDFs, join pictures, pictures to GIF, join videos, join audio. |
| **Protect** (4) | Add or remove a PDF password, watermark, remove photo metadata. |

The drop box also takes Text, Markdown, HTML, SVG, EPUB e-books, old Office and OpenDocument files, and several files at once. Several files at once become one merged PDF (all PDFs), one joined video or audio, an animated GIF or tall picture (all pictures), JPEG/PNG copies, or a ZIP.

Highlights:

| Conversion | What you get |
| --- | --- |
| **PDF → Excel** | Real `.xlsx` with a styled header, frozen top row, auto-filter, auto-sized columns, and real Excel dates. Ruled tables are read directly; unruled PDFs are rebuilt from word positions; scans fall back to OCR. |
| **PDF → Word** | `.docx` via `pdf2docx`, which keeps layout, tables and images. If it is unavailable, a built-in text-only converter keeps the document readable. |
| **PDF → PowerPoint** | One widescreen slide per PDF page, with extracted text in speaker notes. |
| **PDF → JPEG / PNG** | One page → one image; several pages → a `.zip` of numbered images. Choose 100–300 dpi in the page. |
| **PDF → TIFF / BMP** | TIFF keeps every page in one multipage file. BMP returns one image for one page or a ZIP for several pages. |
| **PDF → Text / HTML / Markdown** | Selectable text with page markers and sections. Scans use local OCR when available. |
| **PDF → JSON** | Source metadata plus page dimensions, extracted text, and detected tables. |
| **PDF → CSV** | The same table and date detection as Excel, exported as UTF-8 CSV. |
| **Images → PDF** | Combine PNG, JPG, WebP, AVIF, HEIC, BMP, and TIFF files in the order shown. |
| **Text / Markdown / HTML → PDF** | Unicode-aware local rendering (including right-to-left text). HTML remote URLs and local-file resources are blocked; embedded data-URI images and fonts are allowed. |
| **Word / Excel → PDF** | Paragraphs, headings, bold and italic text, lists, pictures, tables, and printable workbook sheets without Microsoft Office. Wide sheets continue in further column blocks. |
| **Any → PDF / JPG / PNG** | Documents, spreadsheets, e-books, pictures and old Office files become PDFs or images in one step. |
| **Image → Excel** | Drop a PNG/JPG/TIFF/WebP photo of a table and OCR rebuilds the rows and columns. |
| **PDF page tools** | Split into one PDF per page, compress (downscales and re-encodes large pictures at three levels, or to a target size), add a diagonal watermark, number pages, extract/delete page ranges, reorder a complete page list, rotate, crop, or lock/unlock with a password. |
| **Image tools** | Convert one or many PNG, JPG, WebP, AVIF, HEIC, BMP, TIFF, and ICO images; resize, crop, rotate or mirror; join side by side or vertically; turn pictures into an animated GIF. Multiple inputs return a ZIP; JPEG/BMP transparency is flattened to white. |
| **Video tools** | Convert (MP4, WebM, MOV, MKV), compress (level or target MB), trim, rotate or mirror, change speed, remove sound, save frames as pictures, make a GIF, or join clips one after another. |
| **Audio tools** | Convert (MP3, M4A, WAV, OGG, OPUS, FLAC, AAC, and more), compress, trim, change volume or even out loudness, or join recordings. |
| **Data to Any** | Switch between CSV, TSV, Excel, JSON, and XML; CSV → Excel builds formatted workbooks; JSON → CSV flattens object arrays. Formula-like spreadsheet text is neutralized. |
| **Word → Text / HTML** | Export paragraphs and tables in document order as plain text or standalone HTML. |
| **Excel → CSV / JSON** | Export one worksheet as CSV or all worksheets as a ZIP, using saved formula results; JSON includes every non-empty worksheet with structured rows. |
| **Subtitles** | SRT → VTT and VTT → SRT. |
| **Text to QR** | Turn a link or text into a PNG or SVG QR code. |
| **ZIP and 7z** | Pack any files into ZIP or 7z, optionally password-protected; open a ZIP or 7z and save the files inside (plain ZIPs are read in the browser). |
| **EPUB** | EPUB e-books become PDF, text or pictures. |

Extras:

- **Editable preview** — fix any cell, rename headers, tick which columns are dates, or delete rows before downloading.
- **Date detection** — `2026-11-13`, `13/11/2026`, `11/13/2026`, and `13 Nov 2026` become real Excel dates. Day-first vs month-first is decided from the whole file, and ambiguous dates are flagged.
- **Overflow repair** — text that spilled into a neighbouring column is merged back, with a note.
- **Optional offline AI re-read** — if an Ollama instance is reachable, a small model can re-read messy files. Nothing is sent to the cloud.
- **Honest notes** — every conversion tells you which method was used and what to double-check.
- **One page** — a drop box and five color-coded group cards that open one group of tools at a time, search, a focused view per tool, pale-paper light and pine dark themes, a remembered theme switch, keyboard navigation, reduced-motion support, and responsive layouts.
- **Video and audio** use the FFmpeg binary bundled by `imageio-ffmpeg` (GPL). Files up to 10 GB (`QILVESTOIR_MAX_MEDIA_GB`) are streamed to disk and converted in the background with progress and cancel. Two jobs run at a time. The upload is deleted once converted. The result is kept for 2 days, listed under **Fair copies** in the browser that made it, then deleted; kept results plus uploads in flight are capped at 50 GB (`QILVESTOIR_STORAGE_GB`).
- **Target size** — pick a preset or type a number of MB. PDFs and pictures that cannot get that small are made as small as possible and say so; a video too long for the size is refused. A target for pictures can lower their dimensions as well as their quality.
- **Office compression** shrinks the JPG and PNG pictures inside `.docx`, `.pptx` and `.xlsx`; text and layout are left alone.
- **Passwords** — locked ZIPs use AES (Windows Explorer cannot open these; use 7-Zip or similar). Locked 7z files also hide the file names. Uses `pyzipper` (MIT) and `py7zr` (LGPL).
- **PowerPoint, old Office and OpenDocument files** (`.pptx`, `.ppt`, `.doc`, `.xls`, `.odt`, `.ods`, `.odp`, `.rtf`) are converted by LibreOffice. The Docker image includes it; without Docker, install LibreOffice yourself. Macros and linked content are turned off.
- **Quit when you are done** — closing the last app tab stops the local server after a 2-second grace period for refreshes; the **Quit** button does it immediately.

Uploads are limited to 5 GB (`QILVESTOIR_MAX_UPLOAD_GB`) and video and audio to 10 GB (`QILVESTOIR_MAX_MEDIA_GB`), if the disk has room for twice the file. Documents and pictures are converted in memory, so a very large one can still fail; uploads over 200 MB are handled two at a time (over 2 GB, alone) while the rest wait in a line that shows their position. On Linux, uploads over 20 MB are converted in a separate process, so running out of memory fails that one conversion and leaves the app running. Spreadsheet imports and exports are limited to 250,000 cells per worksheet.

---

## Docker deployment

The stack is two containers: the app (Python, internal only) and Caddy (the public entry point). Caddy asks for a username and password before proxying anything, and the app is not exposed directly. Temporary files live on a named Docker volume; the image includes LibreOffice for PowerPoint, old Office, OpenDocument and EPUB conversions.

```bash
cd deploy
cp .env.example .env                  # set BASIC_AUTH_USER and BASIC_AUTH_HASH
docker compose up -d --build          # app + Caddy on 127.0.0.1:8091
# optional offline AI:
docker compose --profile ai up -d     # then: docker compose exec ollama ollama pull qwen2.5:3b
```

Make the password hash with:

```bash
docker run --rm caddy:2-alpine caddy hash-password --plaintext 'NEW_PASSWORD'
# put the printed hash in BASIC_AUTH_HASH (escape every $ as $$), then:
docker compose up -d web
```

`deploy/.env` is git-ignored; commit only the example file. The host port lives in `QILVESTOIR_HTTP_PORT` (default `8091`). Public reachability is provided by the host's tunnel, not by the container, for example `tailscale funnel --bg --https=10000 http://127.0.0.1:8091`.

### Environment variables

| Variable | Default | Purpose |
| --- | --- | --- |
| `PORT` | `8765` | HTTP port inside the container. |
| `QILVESTOIR_HOST` | `127.0.0.1` | Bind address; the container sets `0.0.0.0`. |
| `QILVESTOIR_NO_BROWSER` | unset | `1` stops the app trying to open a browser. |
| `QILVESTOIR_KEEP_ALIVE` | unset | `1` disables the "stop when the last tab closes" behavior and the browser **Quit** button (servers). |
| `QILVESTOIR_STORAGE_GB` | `50` | Ceiling for kept video/audio results plus uploads in flight. |
| `QILVESTOIR_MAX_UPLOAD_GB` | `5` | Largest document or picture upload per request, in GB (fractions allowed). Very large documents convert in memory, so raise this only where the RAM can take it. |
| `QILVESTOIR_MAX_MEDIA_GB` | `10` | Largest video or audio upload per request, in GB (fractions allowed). Media is streamed to disk, so twice the file size must be free. |
| `OLLAMA_HOST` | `http://127.0.0.1:11434` | Ollama base URL for the optional AI re-read. |

`TMPDIR` points at `/data/tmp` in the container; that path is the named volume.

---

## Quick start (without Docker)

### Packaged app

Download the **Qilvestoir-windows** artifact (`Qilvestoir-windows.zip`, unzip it and run `Qilvestoir.exe`), or the **Qilvestoir-macos-apple-silicon** artifact for an Apple Silicon Mac. No Python install is needed. Closing the last app tab or using **Quit** ends the background process.

Neither package is code-signed yet. On macOS use **right-click → Open** if Gatekeeper blocks the first launch; on Windows choose **More info → Run anyway** if SmartScreen warns.

### Windows

1. Install [Python 3.12](https://www.python.org/downloads/windows/) and tick **“Add python.exe to PATH”**.
2. Double-click **`Start PDF Converter.bat`**.

The script creates a `.venv`, installs the dependencies once, starts the app, and opens <http://127.0.0.1:8765>.

### macOS

1. Install Python 3.12 (`brew install python@3.12` or the installer from python.org).
2. Double-click **`Start PDF Converter.command`**.
   If macOS refuses to run it, open Terminal and run `chmod +x "Start PDF Converter.command"` once.

### Manual (any OS)

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
pip install -r requirements-optional.txt  # recommended when wheels are available
python pdf_converter_app.py
```

Then open <http://127.0.0.1:8765>. Close the last app tab, use **Quit**, or press `Ctrl+C` to stop the app.

### Requirements

- **Device:** 64-bit Windows 10/11 or an Apple Silicon Mac for the packaged builds. 4 GB RAM and 2 GB free disk handle everyday files; the app idles around 100 MB. Documents convert in memory, so budget roughly twice the file size in free RAM (and twice the file size in free disk for video and audio jobs).
- **Python 3.10–3.12** recommended. OCR wheels are not available for every newer Python release.
- **Required:** `pdfplumber`, `openpyxl`, `python-docx`, `python-pptx`, `reportlab`, `img2pdf`, `Pillow`, `pypdfium2`, `pypdf`, `markdown`, `xhtml2pdf`, `arabic-reshaper`, `python-bidi`, `imageio-ffmpeg`, `pillow-heif` (HEIC photos), `qrcode` (QR codes), `pyzipper` and `py7zr` (password-protected ZIP and 7z archives).
- **Optional:** `pdf2docx` (best Word layout), `rapidocr-onnxruntime` (scans and photos), LibreOffice (PowerPoint, old Office, OpenDocument and EPUB conversions).

Image and PDF tooling is optional only in the sense that a missing package disables the tools that need it — the app still starts and reports a plain error for those tools.

### Build packages

```bash
python -m pip install -r requirements-build.txt
pyinstaller --noconfirm packaging/qilvestoir.spec
```

Windows produces `dist/Qilvestoir/Qilvestoir.exe`; macOS produces `dist/Qilvestoir.app`. The **Package** GitHub Actions workflow builds both platforms on pushes of `v*` tags, pull requests, or a manual run, zips the Windows folder into `Qilvestoir-windows.zip`, and wraps the macOS app in a DMG. A quick smoke test lives in `packaging/smoke_test.py` and runs against the built binary.

Both builds are onedir bundles — an unpacked folder (`Qilvestoir.exe` beside its libraries on Windows; `Contents/MacOS` plus `Contents/Frameworks` inside the macOS `.app`) — so neither unpacks itself into a temp folder at launch.

---

## How it works

```
Browser (drop box, editable preview)
        │  HTTP
        ▼
ThreadingHTTPServer ──► pdfplumber ──► tables / word positions / text
        │                    └────────► OCR (rapidocr) for scans
        ├──► openpyxl / python-docx / python-pptx → Office and data files
        ├──► pypdfium2 / Pillow / pillow-heif → images, TIFF/BMP, and slide renders
        ├──► pypdf       → merge / split / compress / page and password tools
        ├──► img2pdf / reportlab → created PDFs
        ├──► markdown / xhtml2pdf → offline HTML and Markdown PDFs
        ├──► qrcode / pyzipper / py7zr → QR codes and ZIP/7z archives
        ├──► LibreOffice → PowerPoint, old Office, OpenDocument, EPUB to PDF
        ├──► imageio-ffmpeg → background video and audio jobs
        └──► Ollama      → optional offline re-read
```

### PDF → Excel, in order of preference

1. **Ruled tables** — `pdfplumber.extract_tables()` reads them directly (fastest and most accurate).
2. **Text but no lines** — columns are reconstructed from word x-positions, with a gap-detection threshold and continuation-line merging.
3. **Scan or photo** — RapidOCR finds the text boxes, then the same column reconstruction runs.
4. **Optional AI** — send the extracted text to a local Ollama model and ask for strict JSON. It never invents data by prompt; still verify the result.

### Jobs and results

Video and audio uploads are written to a temporary folder on disk, never held in memory. Two jobs run at a time; further jobs wait. A finished result is listed under **Fair copies** in the browser that created it and deleted after two days, when the storage ceiling is hit, or when you release it. Cancelling a job deletes its files immediately.

---

## API

The UI is a single HTML page, but the endpoints are usable on their own:

| Method | Path | Purpose |
| --- | --- | --- |
| `GET` | `/api/status` | Lists local Ollama models (or `null`). |
| `POST` | `/api/convert` | PDF/image → JSON `{columns, rows, date_cols, notes, method}`. |
| `POST` | `/api/xlsx` | JSON table → `.xlsx`. |
| `POST` | `/api/docx` | PDF → `.docx`. |
| `POST` | `/api/pptx` | PDF → `.pptx`, one slide per page. |
| `POST` | `/api/jpeg` | PDF → `.jpg` or `.zip`; optional `X-Dpi`. |
| `POST` | `/api/png` | PDF → `.png` or `.zip`; optional `X-Dpi`. |
| `POST` | `/api/tiff` | PDF → one multipage `.tiff`; optional `X-Dpi`. |
| `POST` | `/api/bmp` | PDF → `.bmp` or `.zip`; optional `X-Dpi`. |
| `POST` | `/api/text` | PDF → `.txt`, with OCR fallback. |
| `POST` | `/api/csv` | PDF table → `.csv`. |
| `POST` | `/api/html` | PDF → standalone `.html`. |
| `POST` | `/api/markdown` | PDF → `.md`. |
| `POST` | `/api/pdf-to-json` | PDF → page text, dimensions, tables, and metadata as JSON. |
| `POST` | `/api/images-to-pdf` | Multipart images → `.pdf`. |
| `POST` | `/api/docx-to-pdf` | Word `.docx` → `.pdf`. |
| `POST` | `/api/xlsx-to-pdf` | Excel `.xlsx` → `.pdf`. |
| `POST` | `/api/text-to-pdf` | Plain text `.txt` → `.pdf`. |
| `POST` | `/api/markdown-to-pdf` | Markdown `.md` → `.pdf`. |
| `POST` | `/api/html-to-pdf` | HTML → `.pdf`; remote and local-file resources are blocked. |
| `POST` | `/api/any-to-pdf`, `/api/any-to-jpg`, `/api/any-to-png` | Multipart documents and pictures → `.pdf`, `.jpg`, or `.png`. |
| `POST` | `/api/merge-pdf` | Multipart PDFs → merged `.pdf`. |
| `POST` | `/api/split-pdf` | PDF → ZIP with one PDF per page. |
| `POST` | `/api/compress-pdf` | PDF → recompressed `.pdf`; `X-Level` or `X-Target` (MB). |
| `POST` | `/api/watermark-pdf` | PDF + `X-Watermark`, `X-Opacity`, `X-Watermark-Size` → `.pdf`. |
| `POST` | `/api/page-numbers-pdf` | PDF + `X-Position`, `X-Start` → `.pdf`. |
| `POST` | `/api/extract-pdf` | PDF + `X-Pages: 1-3,5` → selected `.pdf`. |
| `POST` | `/api/delete-pdf-pages` | PDF + `X-Pages: 1-3,5` → `.pdf` without those pages. |
| `POST` | `/api/reorder-pdf` | PDF + `X-Pages: 3,1,2` → reordered `.pdf`. |
| `POST` | `/api/rotate-pdf` | PDF + `X-Rotation: 90` → rotated `.pdf`. |
| `POST` | `/api/crop-pdf`, `/api/image-crop` | Multipart file(s) + `X-Left`, `X-Top`, `X-Right`, `X-Bottom` (percent). |
| `POST` | `/api/lock-pdf`, `/api/unlock-pdf` | Multipart PDF + `X-Password`. |
| `POST` | `/api/pdf-pictures` | Multipart PDF → ZIP of the pictures inside. |
| `POST` | `/api/office-to-pdf` | Multipart `.pptx`, `.ppt`, `.doc`, `.xls`, `.odt`, `.ods`, `.odp`, `.rtf` → `.pdf` via LibreOffice. |
| `POST` | `/api/epub-to-text`, `/api/subtitles` | Multipart EPUB → text; `.srt`/`.vtt` → the other subtitle format. |
| `POST` | `/api/data` | Multipart CSV, TSV, XLSX, JSON, or XML + `X-Format` → converted data file. |
| `POST` | `/api/qr` | Multipart text (the `files` field) + `X-Format`: `png` or `svg` → QR code. |
| `POST` | `/api/zip` | Multipart files + optional `X-Format: 7z`, `X-Password` → archive. |
| `POST` | `/api/unpack` | Multipart ZIP or 7z + `X-Password` → unlocked ZIP. |
| `POST` | `/api/pictures-to-gif`, `/api/image-join`, `/api/image-rotate` | Multipart pictures + `X-Seconds`, `X-Direction` or `X-Turn`. |
| `POST` | `/api/office-compress` | Multipart `.docx`, `.pptx` or `.xlsx` + `X-Level`. |
| `POST` | `/api/video-convert`, `/api/audio-convert` | Raw file + `X-Filename`, `X-Format` (audio also `X-Bitrate`) → `{"job": id}`. All video and audio endpoints answer this way. |
| `POST` | `/api/video-compress`, `/api/video-mute` | Raw file + `X-Filename` (compress also `X-Level` or `X-Target`). |
| `POST` | `/api/audio-compress`, `/api/video-compress-gif` | Job; raw audio or GIF + `X-Filename`, `X-Level`. |
| `POST` | `/api/video-trim`, `/api/audio-trim`, `/api/video-gif` | Raw file + `X-Start`, `X-End` (GIF: `X-Length`, `X-Width`, `X-Fps`). |
| `POST` | `/api/video-rotate`, `/api/video-speed`, `/api/video-frames`, `/api/audio-volume` | Job; raw file + `X-Turn`, `X-Speed`, `X-Every` or `X-Change`. |
| `POST` | `/api/video-join`, `/api/audio-join` | Job; the files one after another as the body + `X-Sizes: 1000,2000` (audio also `X-Format`). |
| `GET` | `/api/jobs/<id>`, `/api/jobs/<id>/result` | Job state and progress; the finished file. |
| `POST` | `/api/jobs/<id>/cancel` | Stop a job and delete its files. |
| `POST` | `/api/image-resize`, `/api/image-compress`, `/api/image-strip` | Multipart images + `X-Width`/`X-Height` or `X-Level` (compress also `X-Target`). |
| `POST` | `/api/image-convert` | Multipart images + `X-Image-Format`, optional `X-Quality` → image or ZIP. |
| `POST` | `/api/docx-to-text` | Word `.docx` → `.txt`. |
| `POST` | `/api/docx-to-html` | Word `.docx` → standalone `.html`. |
| `POST` | `/api/xlsx-to-csv` | Excel `.xlsx` → `.csv` or multi-sheet ZIP. |
| `POST` | `/api/xlsx-to-json` | Excel `.xlsx` → structured worksheet JSON. |
| `POST` | `/api/csv-to-xlsx` | CSV → formatted `.xlsx`. |
| `POST` | `/api/json-to-csv` | JSON object array → UTF-8 CSV. |
| `POST` | `/api/ai` | Re-read a file with a local model. Send the file as the body, with `X-Filename` and `X-Model` headers. |
| `GET` | `/api/events` | Server-sent events the page uses to stop the app when its last tab closes. |
| `POST` | `/api/quit` | Stop the app. Requires `X-Qilvestoir-Quit: 1`; refused when `QILVESTOIR_KEEP_ALIVE=1`. |

Single-file routes accept the original file bytes with an `X-Filename` header. Multipart routes use the `files` form field. Image/PDF upload limits default to 5 GB (`QILVESTOIR_MAX_UPLOAD_GB`) and video and audio to 10 GB (`QILVESTOIR_MAX_MEDIA_GB`); the upload-size error and the browser-side check use the same configured values. Spreadsheet worksheets are limited to 250,000 cells. Generated downloads include a URL-encoded `X-Filename` response header plus `X-Method`, `X-Pages`, or `X-Rows` when applicable.

---

## Tests

The suite builds sample PDFs, DOCX, XLSX, and media files on the fly and checks both the converters and the HTTP routes:

```bash
python -m unittest discover -s tests -v
```

The tests live in `tests/test_core.py`, `tests/test_more_tools.py`, and `tests/test_compression.py`. Covered: table extraction and date handling, spreadsheet export, page ranges, Word/Excel/PDF conversions, images and archives, data and subtitle conversion, QR codes, ZIP/7z passwords, target-size compression, video/audio jobs and cancellation, the results retention window, storage ceilings, the quit and last-tab-close lifecycle, and the rebranded page. A few tests need the optional OCR or `pdf2docx` packages and will fail rather than skip when those are missing, so install `requirements-optional.txt` before running the full suite.

The CI workflow runs the suite on Linux for Python 3.10–3.12 and on Windows for 3.12.

---

## Privacy

- Run locally (no Docker), the HTTP server listens on **127.0.0.1** only and is not reachable from your network. In the Docker deployment the app is reachable only through Caddy, behind basic auth.
- Files are processed locally. Ordinary conversions happen in memory and the result is handed straight to the browser.
- Video and audio uploads are streamed to disk, converted in the background, and the upload is deleted once converted. The finished result is kept for two days (or until you delete it) so the page can reload, then deleted. Kept results and uploads in flight are capped by `QILVESTOIR_STORAGE_GB`.
- The page loads no CDN fonts, scripts, or analytics.
- The only optional network call is to **your own** Ollama instance.

---

## Troubleshooting

| Problem | Fix |
| --- | --- |
| “OCR could not be installed” | Use Python 3.10–3.12, then `pip install rapidocr-onnxruntime`. Excel and Word still work without it. |
| Scanned PDF returns nothing | Install OCR (above). Photos need decent lighting and a straight-on angle. |
| Word layout is plain | Install `pdf2docx` for the best PDF → Word layout. Word/Excel → PDF is intentionally a clean, basic conversion rather than exact Microsoft Office fidelity. |
| “These files need LibreOffice” | Install LibreOffice (included in the Docker image and detected automatically on Windows and macOS) to convert PowerPoint, old Office, OpenDocument, or EPUB files. |
| HTML images or styles are missing | HTML → PDF is deliberately offline: remote URLs and local-file resources are blocked. Embed supported images/fonts as data URIs or inline the styles. |
| PDF compression did not shrink much | Compression recompresses streams and removes duplicate objects; image-heavy or already-compressed PDFs may not shrink significantly. |
| A target size was not reached | PDFs and pictures that cannot get that small are made as small as possible and the result says so. A video too long for the target is refused. |
| Locked ZIP will not open in Windows Explorer | Locked ZIPs use AES; open them with 7-Zip or a similar tool (Qilvestoir's own *Open ZIP or 7z* tool reads them too). |
| Spreadsheet is too large | Split the workbook into worksheets under 250,000 cells each. |
| PowerPoint is large | Each PDF page is stored as a high-resolution slide image; use smaller PDFs when possible. |
| Merge order is wrong | Use the up/down buttons beside each selected PDF before merging. |
| Port 8765 already in use | The app detects a running instance and just opens it. Otherwise set `PORT=9000` before starting. |
| First launch of the Windows app is slow | Windows Defender scans a fresh download on its first run; later launches are quick. Keep the `Qilvestoir` folder intact — move or copy the whole folder, not just the `.exe`. |
| Windows blocks the `.bat` | Run `python pdf_converter_app.py` from the project folder instead. |
| Dates look swapped | Check the warning notes: `5/8/2026` is ambiguous. Tick/untick the date column or fix cells in the preview. |
| Big file feels stuck | Scans and 300 dpi renders take time; the page shows progress text. Large OCR jobs can take a minute or more. Uploads over 200 MB may wait in a line that shows their position. |
| Tables come out shifted | Use the editable preview to fix cells, or try the optional AI re-read. |
| 401 from the public URL | Basic auth is enabled but the credentials are missing or incorrect; use the values in `deploy/.env`. |
| App stopped unexpectedly | Closing the last tab stops the server. Set `QILVESTOIR_KEEP_ALIVE=1` to keep it running for servers and remote sessions. |

---

## Project structure

```
qilvestoir/
├── pdf_converter_app.py        # server, converters and the single-page UI
├── Dockerfile                  # python:3.12-slim + LibreOffice, non-root, /data volume
├── .dockerignore
├── deploy/
│   ├── compose.yml             # app + Caddy (basic auth) + optional Ollama
│   ├── Caddyfile
│   └── .env.example            # copy to .env; the real one is git-ignored
├── packaging/
│   ├── qilvestoir.spec         # PyInstaller build (Windows exe, macOS app)
│   └── smoke_test.py           # post-build check of the packaged app
├── assets/                     # favicon, packaging icons and the logo pack (assets/brand/)
├── Start PDF Converter.bat     # one-click setup + run (Windows)
├── Start PDF Converter.command # one-click setup + run (macOS)
├── requirements.txt
├── requirements-optional.txt
├── requirements-build.txt
├── tests/
│   ├── test_core.py
│   ├── test_more_tools.py
│   └── test_compression.py
└── .github/
    ├── ISSUE_TEMPLATE/
    ├── workflows/
    │   ├── ci.yml
    │   └── package.yml
    ├── CODEOWNERS
    ├── dependabot.yml
    └── pull_request_template.md
```

The whole app is one dependency-light Python file, so it is easy to read, audit, and modify. New conversion libraries are loaded only by the tools that need them.

---

## Brand

Qilvestoir is a quiet scriptorium on your own machine — *quill* + *vest* (to clothe) + *-oir* (a place), said "kil-ves-TWAR". Converting a document is transcription: the same words, rewritten in a new hand.

The mark is a circle badge: a pine disc, a thin mint inner ring, and a Q whose tail is a pen nib. The palette is only Pine `#0E2B22`, Mint `#4FD6A0` and Pale `#F2F8F5`: light mode is a pale page with pine text and a mint primary action; dark mode is a pine page with pale text and mint accents. Headings use Sora, body text Inter, and filenames and formats JetBrains Mono, each falling back to system fonts so the app makes no external requests. The full logo pack — lockups, wordmark, app icons, favicons, social preview and `BRAND.md` — lives in [`assets/brand/`](assets/brand/); the favicon and packaging icons derive from the same badge.

The interface speaks in the same voice: converting is **Transcribing…**, finished output is a **fair copy** under **Fair copies**, the drop box says *Lay your document on the desk*, success says *Done. Your copy is on the desk.*, an unsupported file answers *The ink smudged. That format isn't supported yet.*, and the launcher says *Lighting the lamp…* and *Lamp out. Nothing was kept.* The top bar carries the badge *Local only - no upload*.

Built with open-source tools: pdfplumber, pypdf, pypdfium2, openpyxl, python-docx, python-pptx, reportlab, img2pdf, Pillow, markdown, xhtml2pdf, RapidOCR, pdf2docx, qrcode, pyzipper, py7zr, LibreOffice, and FFmpeg (via `imageio-ffmpeg`).

## Contributing

Bug reports and pull requests are welcome. Please read [CONTRIBUTING.md](CONTRIBUTING.md) and [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md) first. For security issues, follow [SECURITY.md](SECURITY.md) instead of opening a public issue.

## License

[MIT](LICENSE) © 2026 farrel frizzy. Qilvestoir branding: all rights reserved.
