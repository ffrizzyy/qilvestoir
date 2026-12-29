@echo off
setlocal
cd /d "%~dp0"
title Qilvestoir (local)
where python >nul 2>nul
if errorlevel 1 (
  echo Python is not installed. Opening the download page...
  echo Install Python 3.12 and TICK "Add python.exe to PATH", then double-click this file again.
  start https://www.python.org/downloads/windows/
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
  echo Lighting the lamp. First-run setup takes a few minutes...
  python -m venv .venv || goto :fail
  ".venv\Scripts\python.exe" -m pip install --upgrade pip
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt || goto :fail
  ".venv\Scripts\python.exe" -m pip install rapidocr-onnxruntime
  if errorlevel 1 echo NOTE: OCR could not be installed, so scanned files will not work. Python 3.10-3.12 is recommended.
)
".venv\Scripts\python.exe" -c "import pdfplumber, openpyxl, docx, pptx, reportlab, img2pdf, PIL, pypdfium2, pypdf, markdown, xhtml2pdf, imageio_ffmpeg, pillow_heif, qrcode, pyzipper, py7zr" >nul 2>nul
if errorlevel 1 (
  echo Updating Qilvestoir's conversion tools...
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt || goto :fail
)
".venv\Scripts\python.exe" -c "import pdf2docx" >nul 2>nul
if errorlevel 1 (
  echo Installing the Word converter. One time only...
  ".venv\Scripts\python.exe" -m pip install pdf2docx
  if errorlevel 1 echo NOTE: pdf2docx could not be installed, so PDF to Word will use a basic text-only converter.
)
echo Opening your scriptorium. Close this window to stop the app.
".venv\Scripts\python.exe" pdf_converter_app.py
echo Lamp out. Nothing was kept.
pause
exit /b 0
:fail
echo Setup failed. Check your internet connection and try again.
rmdir /s /q .venv
pause
exit /b 1
