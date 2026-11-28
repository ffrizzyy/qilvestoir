# Contributing

Thanks for taking the time to improve Qilvestoir. This project is small on purpose: one Python file, no build step, no framework. Keep changes in that spirit.

## Ways to help

- **Report a bug** — open an issue with the PDF type, the method shown in the app, and what came out wrong. Do **not** attach private documents; a redacted page or a synthetic sample is enough.
- **Suggest a feature** — open an issue and explain the real workflow it unblocks.
- **Improve extraction** — date parsing, column detection and OCR cleanup are the highest-value areas.
- **Improve docs** — clearer setup steps and troubleshooting entries are always welcome.

## Development setup

```bash
git clone https://github.com/ffrizzyy/pdf-converter.git
cd pdf-converter
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
pip install -r requirements-optional.txt  # best Word layout and OCR, when available
python pdf_converter_app.py
```

The app opens at <http://127.0.0.1:8765>. There is no build step. Run the automated tests with:

```bash
python -m unittest discover -s tests -v
```

Also test by hand with representative PDFs, images, Word documents, and workbooks. Exercise each conversion group and check keyboard navigation, responsive layouts, reduced motion, and browser console errors.

## Guidelines

- Keep the app **local-first**. No analytics, no telemetry, no uploads, no cloud API calls. Optional AI must stay on localhost.
- Stay dependency-light. Prefer the standard library, then `pdfplumber` / `openpyxl`. New heavy dependencies need a clear user-facing purpose.
- Keep optional features optional. `pdf2docx` and OCR live in `requirements-optional.txt`; if either is missing, the app must still start and explain what to install.
- Match the existing style: small functions, plain names, short comments that explain *why*.
- Never invent table data. When extraction is uncertain, add a note to `notes` so the user can check.
- Python 3.10+ compatibility. Avoid syntax or APIs that break on 3.10.

## Pull requests

1. Fork the repo and create a branch: `fix/date-detection` or `feat/rotate-pages`.
2. Make one focused change. Describe the before/after behaviour in the PR.
3. Run `python -m unittest discover -s tests -v`.
4. Confirm the app still starts and representative tools in all three groups work.
5. Include the exact command you used to test, and the kind of PDF you tested with.
6. Link the issue the PR closes, if any.

Small, focused PRs are reviewed fastest. Please do not reformat unrelated code.

## Commit messages

Use a short imperative subject, optionally with a conventional prefix:

```
fix: keep years on dates without one
feat: add PDF page rotation
docs: clarify macOS setup
```

## Security

Do not report vulnerabilities in public issues. See [SECURITY.md](SECURITY.md).

## Code of conduct

By participating, you agree to follow [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md).
