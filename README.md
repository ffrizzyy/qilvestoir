# Qilvestoir

*Same words. New clothes.*

A free, local-only document studio with a polished drag-and-drop browser page. Convert PDFs, create PDFs, and use everyday page tools — all without uploading a single byte.

![Python](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12-3776AB?logo=python&logoColor=white)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-555)
![Privacy](https://img.shields.io/badge/privacy-100%25%20local-2ea44f)
![License](https://img.shields.io/badge/license-MIT-blue)
[![CI](https://github.com/ffrizzyy/pdf-converter/actions/workflows/ci.yml/badge.svg)](https://github.com/ffrizzyy/pdf-converter/actions/workflows/ci.yml)

No upload. No account. No limits. No API keys or telemetry. The server binds to `127.0.0.1` only, and the page has no external assets.

---

## Features

| Tool group | Available conversions |
| --- | --- |
| **Convert from PDF** | Excel, Word, PowerPoint, JPEG, PNG, Text, CSV, HTML, and Markdown. |
| **Create PDF** | Images, Word `.docx`, and Excel `.xlsx`. |
| **PDF tools** | Merge PDFs, extract selected pages, and rotate every page. |

Highlights:

| Conversion | What you get |
| --- | --- |
| **PDF → Excel** | Real `.xlsx` with a styled header, frozen top row, auto-filter, auto-sized columns, and real Excel dates. Ruled tables are read directly; unruled PDFs are rebuilt from word positions; scans fall back to OCR. |
| **PDF → Word** | `.docx` via `pdf2docx`, which keeps layout, tables and images. If it is unavailable, a built-in text-only converter keeps the document readable. |
| **PDF → PowerPoint** | One widescreen slide per PDF page, with extracted text in speaker notes. |
| **PDF → JPEG / PNG** | One page → one image; several pages → a `.zip` of numbered images. Choose 50–400 dpi. |
| **PDF → Text / HTML / Markdown** | Selectable text with page markers and sections. Scans use local OCR when available. |
| **PDF → CSV** | The same table and date detection as Excel, exported as UTF-8 CSV. |
| **Images → PDF** | Combine PNG, JPG, WebP, BMP, and TIFF files in the order shown. |
| **Word / Excel → PDF** | Clean, basic paragraphs, headings, tables, and printable workbook sheets without Microsoft Office. |
| **Image → Excel** | Drop a PNG/JPG/TIFF/WebP photo of a table and OCR rebuilds the rows and columns. |

Extras:

- **Editable preview** — fix any cell, rename headers, tick which columns are dates, or delete rows before downloading.
- **Date detection** — `2026-11-13`, `13/11/2026`, `11/13/2026`, and `13 Nov 2026` become real Excel dates. Day-first vs month-first is decided from the whole file, and ambiguous dates are flagged.
- **Overflow repair** — text that spilled into a neighbouring column is merged back, with a note.
- **Optional offline AI re-read** — if you have [Ollama](https://ollama.com) running locally, a small model can re-read messy files. Nothing is sent to the cloud.
- **Honest notes** — every conversion tells you which method was used and what to double-check.
- **Quiet scriptorium** — 15 tools in three clear groups, with Qilvestoir's parchment-and-ink themes, a remembered light/dark switch, keyboard navigation, reduced-motion support, and responsive layouts for Windows and macOS.

---

## Quick start

### Packaged app

Download the **Qilvestoir-windows** artifact for `Qilvestoir.exe`, or the **Qilvestoir-macos-apple-silicon** artifact for an Apple Silicon Mac. No Python install is needed. Closing the last app tab or using **Quit** stops the background process. The macOS build is unsigned, so use **right-click → Open** if Gatekeeper blocks the first launch.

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

- **Python 3.10–3.12** recommended. OCR wheels are not available for every newer Python release.
- **Required:** `pdfplumber`, `openpyxl`, `python-docx`, `python-pptx`, `reportlab`, `img2pdf`, `Pillow`, `pypdfium2`, and `pypdf`.
- **Optional:** `pdf2docx` (best Word layout), `rapidocr-onnxruntime` (scans and photos).

`requirements.txt` contains everything needed for the full tool set. Optional packages live separately so an unavailable OCR wheel does not block setup:

```bash
pip install -r requirements.txt
pip install -r requirements-optional.txt
```

### Build packages

```bash
python -m pip install -r requirements-build.txt
pyinstaller --noconfirm packaging/qilvestoir.spec
```

Windows produces `dist/Qilvestoir.exe`; macOS produces `dist/Qilvestoir.app`. The **Package** GitHub Actions workflow builds both platforms and also wraps the macOS app in a DMG.

---

## How it works

```
Browser (drag & drop, editable preview)
        │  HTTP on 127.0.0.1
        ▼
ThreadingHTTPServer ──► pdfplumber ──► tables / word positions / text
        │                    └────────► OCR (rapidocr) for scans
        ├──► openpyxl / python-docx / python-pptx → Office files
        ├──► pypdfium2 / Pillow → images and slide renders
        ├──► pypdf       → merge / extract / rotate
        ├──► img2pdf / reportlab → created PDFs
        └──► Ollama      → optional offline re-read
```

### PDF → Excel, in order of preference

1. **Ruled tables** — `pdfplumber.extract_tables()` reads them directly (fastest and most accurate).
2. **Text but no lines** — columns are reconstructed from word x-positions, with a gap-detection threshold and continuation-line merging.
3. **Scan or photo** — RapidOCR finds the text boxes, then the same column reconstruction runs.
4. **Optional AI** — send the extracted text to a local Ollama model and ask for strict JSON. Never invents data by prompt; still verify.

### API

The UI is a single HTML page, but the endpoints are usable on their own:

| Method | Path | Purpose |
| --- | --- | --- |
| `GET` | `/api/status` | Lists local Ollama models (or `null`). |
| `POST` | `/api/convert` | PDF/image → JSON `{columns, rows, date_cols, notes, method}`. |
| `POST` | `/api/xlsx` | JSON table → `.xlsx`. |
| `POST` | `/api/docx` | PDF → `.docx`. |
| `POST` | `/api/pptx` | PDF → `.pptx`, one slide per page. |
| `POST` | `/api/jpeg` | PDF → `.jpg` or `.zip`. |
| `POST` | `/api/png` | PDF → `.png` or `.zip`. |
| `POST` | `/api/text` | PDF → `.txt`, with OCR fallback. |
| `POST` | `/api/csv` | PDF table → `.csv`. |
| `POST` | `/api/html` | PDF → standalone `.html`. |
| `POST` | `/api/markdown` | PDF → `.md`. |
| `POST` | `/api/images-to-pdf` | Multipart images → `.pdf`. |
| `POST` | `/api/docx-to-pdf` | Word `.docx` → `.pdf`. |
| `POST` | `/api/xlsx-to-pdf` | Excel `.xlsx` → `.pdf`. |
| `POST` | `/api/merge-pdf` | Multipart PDFs → merged `.pdf`. |
| `POST` | `/api/extract-pdf` | PDF + `X-Pages: 1-3,5` → selected `.pdf`. |
| `POST` | `/api/rotate-pdf` | PDF + `X-Rotation: 90` → rotated `.pdf`. |
| `POST` | `/api/ai` | Re-read the last upload with a local model. |

Single-file routes accept the original file bytes with an `X-Filename` header. Image/PDF upload limits are 200 MB. Generated downloads include a URL-encoded `X-Filename` response header.

Environment variables: `PORT` (default `8765`), `OLLAMA_HOST` (default `http://127.0.0.1:11434`).

---

## Privacy

- The HTTP server listens on **127.0.0.1** only; it is not reachable from your network.
- Files are processed in memory and temporary files are deleted after use.
- The page loads no CDN fonts, scripts, or analytics.
- The only optional network call is to **your own** Ollama instance on localhost.
- Nothing is stored after the app stops.

---

## Troubleshooting

| Problem | Fix |
| --- | --- |
| “OCR could not be installed” | Use Python 3.10–3.12, then `pip install rapidocr-onnxruntime`. Excel and Word still work without it. |
| Scanned PDF returns nothing | Install OCR (above). Photos need decent lighting and a straight-on angle. |
| Word layout is plain | Install `pdf2docx` for the best PDF → Word layout. Word/Excel → PDF is intentionally a clean, basic conversion rather than exact Microsoft Office fidelity. |
| PowerPoint is large | Each PDF page is stored as a high-resolution slide image; use smaller PDFs when possible. |
| Merge order is wrong | Use the up/down buttons beside each selected PDF before merging. |
| Port 8765 already in use | The app detects a running instance and just opens it. Otherwise set `PORT=9000` before starting. |
| Windows blocks the `.bat` | Run `python pdf_converter_app.py` from the project folder instead. |
| Dates look swapped | Check the warning notes: `5/8/2026` is ambiguous. Tick/untick the date column or fix cells in the preview. |
| Big file feels stuck | Scans and 300 dpi renders take time; the page shows progress text. Large OCR jobs can take a minute or more. |
| Tables come out shifted | Use the editable preview to fix cells, or try the optional AI re-read. |

---

## Project structure

```
PDF-Converter/
├── pdf_converter_app.py        # server, converters and the single-page UI
├── Start PDF Converter.bat     # one-click setup + run (Windows)
├── Start PDF Converter.command # one-click setup + run (macOS)
├── requirements.txt
├── requirements-optional.txt
├── README.md
├── LICENSE
├── CONTRIBUTING.md
├── CODE_OF_CONDUCT.md
├── SECURITY.md
├── tests/
│   └── test_core.py
└── .github/
    ├── ISSUE_TEMPLATE/
    ├── workflows/
    │   └── ci.yml
    ├── CODEOWNERS
    ├── dependabot.yml
    └── pull_request_template.md
```

The whole app is one dependency-light Python file, so it is easy to read, audit, and modify. New conversion libraries are loaded only by the tools that need them.

---

## Contributing

Bug reports and pull requests are welcome. Please read [CONTRIBUTING.md](CONTRIBUTING.md) and [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md) first. For security issues, follow [SECURITY.md](SECURITY.md) instead of opening a public issue.

## License

[MIT](LICENSE) © 2026 farrel frizzy
