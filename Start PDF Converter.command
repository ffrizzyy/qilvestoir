#!/bin/bash
cd "$(dirname "$0")"
if ! command -v python3 >/dev/null; then
  echo "Python 3 is not installed. Opening the download page..."
  open https://www.python.org/downloads/
  read -p "Install Python 3.12, then run this again. Press Enter."
  exit 1
fi
if [ ! -x .venv/bin/python ]; then
  echo "Lighting the lamp. First-run setup takes a few minutes..."
  python3 -m venv .venv && .venv/bin/pip install -r requirements.txt || { rm -rf .venv; echo "Setup failed."; read -p "Press Enter."; exit 1; }
  .venv/bin/pip install rapidocr-onnxruntime || echo "NOTE: OCR not installed; scanned files will not work."
fi
if ! .venv/bin/python -c "import pdfplumber, openpyxl, docx, pptx, reportlab, img2pdf, PIL, pypdfium2, pypdf, markdown, xhtml2pdf, imageio_ffmpeg, pillow_heif, qrcode, pyzipper, py7zr" >/dev/null 2>&1; then
  echo "Updating Qilvestoir's conversion tools..."
  .venv/bin/pip install -r requirements.txt || { echo "Setup failed."; exit 1; }
fi
if ! .venv/bin/python -c "import pdf2docx" >/dev/null 2>&1; then
  echo "Installing the Word converter (one time)..."
  .venv/bin/pip install pdf2docx || echo "NOTE: pdf2docx could not be installed; PDF to Word will use a basic text-only converter."
fi
echo "Opening your scriptorium. Close this window to stop the app."
.venv/bin/python pdf_converter_app.py
echo "Lamp out. Nothing was kept."
