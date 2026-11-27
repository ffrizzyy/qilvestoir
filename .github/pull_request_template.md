## What changed

<!-- One or two sentences. What behaviour is different now? -->

## Why

<!-- The problem this solves. Link the issue: Closes #123 -->

## How I tested

<!--
Exact steps and the kind of file used, e.g.:
- Ran `python pdf_converter_app.py`
- PDF → Excel with a 4-page ruled table and a scanned page
- PDF → Word with pdf2docx installed and removed
- PDF → JPEG at 150 dpi (single page and 5 pages)
-->

## Checklist

- [ ] `python -m unittest discover -s tests -v` passes.
- [ ] The app still starts and all three tabs work.
- [ ] Optional features still degrade gracefully (no `pdf2docx`, no OCR, no Ollama).
- [ ] No new network calls, telemetry, or uploads were added.
- [ ] I updated the README or notes if behaviour changed.
- [ ] I did not reformat unrelated code.

## Screenshots (optional)

<!-- Before/after, if it helps. Do not include private documents. -->
