# Security Policy

## Supported versions

This project ships from `main`. Fixes land on `main`; there are no long-term support branches.

| Version | Supported |
| --- | --- |
| `main` (latest) | ✅ |
| Older commits | ❌ |

## Reporting a vulnerability

Please **do not open a public issue** for a security problem.

Use GitHub's private vulnerability reporting:

1. Go to the **Security** tab of this repository.
2. Click **Report a vulnerability**.
3. Describe the issue, the impact, and the smallest reproduction you can share.

If private reporting is unavailable, contact [@ffrizzyy](https://github.com/ffrizzyy) through GitHub to arrange a private channel.

You can expect an initial response within a few days. Please give reasonable time for a fix before disclosing publicly.

## What is in scope

- The local HTTP server (`pdf_converter_app.py`): request handling, path/header handling, denial of service through crafted uploads, and any way to make it listen beyond `127.0.0.1`.
- Unsafe handling of untrusted files: PDFs, images, filenames, and table data.
- Leakage of local files or environment data through the UI or API.
- Dependency vulnerabilities that are reachable through normal use.

## What is out of scope

- The app intentionally listens on `127.0.0.1` without authentication. Anyone with access to your logged-in desktop session can already use your files; do not expose the port to a network.
- Optional local AI output. A small model can produce wrong data; that is a correctness issue, not a vulnerability.
- Bugs in third-party converters (`pdfplumber`, `pdf2docx`, `rapidocr-onnxruntime`). Report those upstream, but tell us if the app needs a workaround.

## Design notes

- No uploads, no telemetry, no analytics, no cloud calls.
- Temporary files are created with `tempfile` and removed in `finally` blocks.
- The only outbound request is to a local Ollama instance, and only when you click **Re-read with local AI**.
- HTML is served from a constant string; user data is rendered with `textContent` in the browser.
