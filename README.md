# PDF Converter (local)

A free, local-first PDF converter with a drag-and-drop browser page. Turn PDFs into **Excel**, **Word**, or **JPEG** — and photos/scans into Excel — without uploading a single byte.

![Python](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12-3776AB?logo=python&logoColor=white)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-555)
![Privacy](https://img.shields.io/badge/privacy-100%25%20local-2ea44f)
![License](https://img.shields.io/badge/license-MIT-blue)
[![CI](https://github.com/ffrizzyy/pdf-converter/actions/workflows/ci.yml/badge.svg)](https://github.com/ffrizzyy/pdf-converter/actions/workflows/ci.yml)

No account. No API keys. No telemetry. The server binds to `127.0.0.1` only, and the page has no external assets.

---

## Features

| Conversion | What you get |
| --- | --- |
| **PDF → Excel** | Real `.xlsx` with a styled header, frozen top row, auto-filter, auto-sized columns, and real Excel dates. Ruled tables are read directly; unruled PDFs are rebuilt from word positions; scans fall back to OCR. |
| **PDF → Word** | `.docx` via `pdf2docx`, which keeps layout, tables and images. If it is unavailable, a built-in text-only converter keeps the document readable. Scanned PDFs are read with OCR. |
| **PDF → JPEG** | One page → one `.jpg`; several pages → a single `.zip` of numbered `.jpg` files. Choose 100 / 150 / 200 / 300 dpi. |
| **Image → Excel** | Drop a PNG/JPG/TIFF/WebP photo of a table and OCR rebuilds the rows and columns. |

Extras:

- **Editable preview** — fix any cell, rename headers, tick which columns are dates, or delete rows before downloading.
- **Date detection** — `2026-11-13`, `13/11/2026`, `11/13/2026`, and `13 Nov 2026` become real Excel dates. Day-first vs month-first is decided from the whole file, and ambiguous dates are flagged.
- **Overflow repair** — text that spilled into a neighbouring column is merged back, with a note.
- **Optional offline AI re-read** — if you have [Ollama](https://ollama.com) running locally, a small model can re-read messy files. Nothing is sent to the cloud.
- **Honest notes** — every conversion tells you which method was used and what to double-check.

---

## Quick start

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
python pdf_converter_app.py
```

Then open <http://127.0.0.1:8765>. Close the terminal (or press `Ctrl+C`) to stop the app.

### Requirements

- **Python 3.10–3.12** recommended. OCR wheels are not available for every newer Python release.
- **Core:** `pdfplumber`, `openpyxl`, `python-docx`
- **Optional:** `pdf2docx` (best Word layout), `rapidocr-onnxruntime` (scans and photos)

Install only what you need:

```bash
pip install pdfplumber openpyxl python-docx          # Excel + basic Word
pip install pdf2docx                                 # better Word layout
pip install rapidocr-onnxruntime                     # OCR for scans/photos
```

---

## How it works

```
Browser (drag & drop, editable preview)
        │  HTTP on 127.0.0.1
        ▼
ThreadingHTTPServer ──► pdfplumber ──► tables / word positions
        │                    └────────► OCR (rapidocr) for scans
        ├──► openpyxl   → .xlsx
        ├──► pdf2docx   → .docx (fallback: python-docx)
        ├──► pypdfium2  → .jpg / .zip
        └──► Ollama     → optional offline re-read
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
| `POST` | `/api/docx` | PDF → `.docx` (`X-Filename` header). |
| `POST` | `/api/jpeg` | PDF → `.jpg` or `.zip` (`X-Filename`, `X-Dpi` headers). |
| `POST` | `/api/ai` | Re-read the last upload with a local model. |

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
| Word layout is plain | Install `pdf2docx` for layout, tables and images. |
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

The whole app is one dependency-light Python file, so it is easy to read, audit, and modify.

---

## Contributing

Bug reports and pull requests are welcome. Please read [CONTRIBUTING.md](CONTRIBUTING.md) and [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md) first. For security issues, follow [SECURITY.md](SECURITY.md) instead of opening a public issue.

## License

[MIT](LICENSE) © 2026 farrel frizzy
