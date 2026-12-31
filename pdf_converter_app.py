#!/usr/bin/env python3
"""
pdf_converter_app.py - Qilvestoir, a local-only document studio.

Everything runs on your own computer. Nothing is uploaded anywhere.

SETUP (once)
    pip install -r requirements.txt
    pip install -r requirements-optional.txt  # better Word layout and OCR for scans
    # optional local AI re-read for messy files: install Ollama, then pull qwen2.5:3b

RUN
    python pdf_converter_app.py               # opens http://127.0.0.1:8765 in your browser

TOOLS
    Convert PDF to Excel, Word, PowerPoint, JPEG, PNG, TIFF, BMP, Text, CSV, HTML, Markdown, or JSON.
    Create PDFs from images, text, Markdown, HTML, Word, or Excel.
    Merge, split, compress, watermark, number, extract, delete, reorder, or rotate PDF pages.
    Convert Word, Excel, CSV, JSON, and common image formats locally.

HOW PDF -> EXCEL WORKS (tries in this order)
    1. PDF has ruled tables      -> read them directly (fast, most accurate)
    2. PDF has text but no lines -> rebuild columns from word positions
    3. Scan / photo              -> OCR (rapidocr), then rebuild columns from positions
    + Dates are detected and turned into real Excel dates.
    + Optional button: re-read with a local AI model (Ollama) for hard cases.
    + You can edit every cell in the preview before downloading.
"""
import base64, contextlib, csv, html, io, json, math, multiprocessing, os, re, secrets, shutil, subprocess, sys, tempfile, threading, time, urllib.request, webbrowser, zipfile
from collections import Counter, deque
from datetime import date, datetime
from email.message import Message
from email.parser import BytesParser
from email.policy import default as email_policy
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from statistics import median
from urllib.parse import quote, unquote

HOST = os.environ.get("QILVESTOIR_HOST", "127.0.0.1")
PORT = int(os.environ.get("PORT", 8765))
OLLAMA = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434")
TAB_CLOSE_GRACE_SECONDS = 2
KEEP_ALIVE = os.environ.get("QILVESTOIR_KEEP_ALIVE") == "1"
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".avif", ".heic", ".heif")
try:  # iPhone HEIC photos; without the package those files are reported as unreadable
    from pillow_heif import register_heif_opener

    register_heif_opener()
except ImportError:
    pass
PDF_MIME = "application/pdf"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
def env_gb(name, default):
    """A size limit named by the environment, in GB, as bytes; unset or blank means the default."""
    raw = os.environ.get(name, "").strip()
    if not raw:
        return int(default * 1024 ** 3)
    try:
        gigabytes = float(raw)
    except ValueError:
        raise SystemExit(f"{name} must be a number of GB, not {raw!r}.") from None
    if not (0 < gigabytes and math.isfinite(gigabytes)):
        raise SystemExit(f"{name} must be a positive number of GB.")
    return int(gigabytes * 1024 ** 3)


def gb_label(size):
    return f"{size / 1024 ** 3:g} GB"


MAX_UPLOAD_BYTES = env_gb("QILVESTOIR_MAX_UPLOAD_GB", 5)
# These uploads are held in memory, so only a few of those bigger than this are handled at once.
LARGE_UPLOAD_BYTES = 200 * 1024 * 1024
LARGE_UPLOAD_WAIT_SECONDS = 60 * 60
UPLOAD_STALL_SECONDS = 120  # a sender that goes quiet must not hold up the line
LARGE_UPLOADS_AT_ONCE = 2
HUGE_UPLOAD_BYTES = 2 * 1024 * 1024 * 1024  # bigger than this runs alone
# On Linux, bigger uploads are converted in a process of their own. If memory runs out,
# the system stops that process and the server, with everyone else's work, carries on.
ISOLATE_BYTES = 20 * 1024 * 1024
ISOLATE_CONVERSIONS = sys.platform.startswith("linux")
OUT_OF_MEMORY = "This file needed more memory than the server has. Try a smaller file."


class WaitingLine:
    """A few places, filled in order of arrival. A big job can take more than one."""

    def __init__(self, places):
        self.places = places
        self.tickets = deque()
        self.changed = threading.Condition()

    def join(self, timeout, name="", takes=1):
        """Wait for a turn. Returns a ticket to pass to leave(), or None if the wait ran out."""
        ticket = [name, min(takes, self.places)]
        with self.changed:
            self.tickets.append(ticket)
            if self.changed.wait_for(lambda: any(item is ticket for item in self._running()), timeout):
                return ticket
            self._remove(ticket)
        return None

    def leave(self, ticket):
        with self.changed:
            self._remove(ticket)

    def _running(self):  # the front of the line, as far as the places go
        running, taken = [], 0
        for item in self.tickets:
            taken += item[1]
            if taken > self.places:
                break
            running.append(item)
        return running

    def _remove(self, ticket):  # by identity: two senders could give the same name
        del self.tickets[next(index for index, item in enumerate(self.tickets) if item is ticket)]
        self.changed.notify_all()

    def position(self, name):
        """0 while converting, 1 for next in line and so on; None if not here."""
        with self.changed:
            running = len(self._running())
            for index, item in enumerate(self.tickets):
                if name and item[0] == name:
                    return max(0, index - running + 1)
        return None


LARGE_UPLOADS = WaitingLine(LARGE_UPLOADS_AT_ONCE)
MAX_MEDIA_BYTES = env_gb("QILVESTOIR_MAX_MEDIA_GB", 10)  # video and audio are streamed through disk, never held in memory
MAX_SPREADSHEET_CELLS = 250_000

# xhtml2pdf refuses local resources over 20 MB, and a 23 MB macOS font becomes a huge data URI
MAX_EMBEDDED_FONT_BYTES = 8 * 1024 * 1024


class RequestError(RuntimeError):
    def __init__(self, message, status=400):
        super().__init__(message)
        self.status = status


def friendly_error(error):
    """What to tell the user when a library, not our own checks, rejects a file."""
    if isinstance(error, RuntimeError) and type(error).__name__ != "PdfiumError":
        return str(error)
    detail = f"{type(error).__name__} {error!r}"
    if re.search(r"password|not been decrypted|FileNotDecrypted", detail, re.I):
        return "This PDF is password-protected. Remove the password, then try again."
    if re.search(r"PdfStreamError|PdfReadError|PDFSyntaxError|PdfiumError|EmptyFileError|BadZipFile|PackageNotFoundError", detail):
        return "This file looks damaged, or is not really the type its name says."
    return f"{type(error).__name__}: {error}"


def safe_filename(filename):
    name = re.split(r"[/\\]", unquote(filename or "document"))[-1]
    name = re.sub(r'[\x00-\x1f<>:"/\\|?*]', "_", name).strip(" .")
    return name or "document"


def output_stem(filename):
    return re.sub(r"\.[^.]+$", "", safe_filename(filename)) or "document"


def result_headers(filename, method=None, pages=None, rows=None):
    headers = {"X-Filename": quote(safe_filename(filename))}
    if method:
        headers["X-Method"] = method
    if pages is not None:
        headers["X-Pages"] = pages
    if rows is not None:
        headers["X-Rows"] = rows
    return headers


def parse_page_ranges(spec, page_count):
    selected = []
    for part in re.sub(r"\s+", "", spec or "").split(","):
        if not part:
            continue
        bounds = part.split("-")
        if len(bounds) == 1 and bounds[0].isdigit():
            start = end = int(bounds[0])
        elif len(bounds) == 2 and all(bound.isdigit() for bound in bounds):
            start, end = map(int, bounds)
        else:
            raise RuntimeError("Use page ranges such as 1-3,5,8-10.")
        if start > end:
            start, end = end, start
        if start < 1 or end > page_count:
            raise RuntimeError(f"Page numbers must be between 1 and {page_count}.")
        selected.extend(range(start - 1, end))
    if not selected:
        raise RuntimeError("Enter at least one page number, such as 1-3,5.")
    return list(dict.fromkeys(selected))


def multipart_files(body, content_type):
    """[(filename, bytes)] from a form upload, copying each file only once."""
    if "multipart/form-data" not in (content_type or ""):
        raise RuntimeError("Upload files using multipart form data.")
    headers = BytesParser(policy=email_policy)
    boundary = headers.parsebytes(f"Content-Type: {content_type}\r\n\r\n".encode(), headersonly=True).get_boundary()
    unreadable = "The upload could not be read."
    if not boundary:
        raise RuntimeError(unreadable)
    delimiter = b"\r\n--" + boundary.encode()
    if body.startswith(delimiter[2:]):
        position = len(delimiter) - 2
    else:
        position = body.find(delimiter)
        if position < 0:
            raise RuntimeError(unreadable)
        position += len(delimiter)
    files = []
    while not body.startswith(b"--", position):
        line_end = body.find(b"\r\n", position)
        header_end = body.find(b"\r\n\r\n", line_end)
        end = body.find(delimiter, header_end + 4)
        if min(line_end, header_end, end) < 0:
            raise RuntimeError(unreadable)
        part = headers.parsebytes(body[line_end + 2:header_end + 4], headersonly=True)
        if part.get_content_disposition() == "form-data" and part.get_filename():
            files.append((safe_filename(part.get_filename()), body[header_end + 4:end]))
        position = end + len(delimiter)
    if not files:
        raise RuntimeError("Choose at least one file.")
    return files

# ----------------------------------------------------------------------------
# Dates
# ----------------------------------------------------------------------------
MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
MONTHS.update({"mei": 5, "agu": 8, "agt": 8, "okt": 10, "des": 12, "ags": 8})
RX_NUM = re.compile(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$")
RX_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
RX_DMON = re.compile(r"^(\d{1,2})\s+([A-Za-z]{3,9})\.?(?:\s+(\d{4}))?$")
RX_START = re.compile(r"^(\d{1,2}[/.-]\d{1,2}[/.-]\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2}\s+[A-Za-z]{3,9}\.?(?:\s+\d{4})?)(?=\s|$)")


def month_of(word):
    return MONTHS.get(word.lower()[:3])


def parse_date_str(s):
    s = s.strip()
    m = RX_ISO.match(s)
    if m:
        return ("iso", int(m[1]), int(m[2]), int(m[3]))
    m = RX_NUM.match(s)
    if m:
        return ("num", int(m[1]), int(m[2]), int(m[3]))
    m = RX_DMON.match(s)
    if m and month_of(m[2]):
        return ("dmon", int(m[1]), month_of(m[2]), int(m[3]) if m[3] else None)
    return None


def split_leading_date(s):
    """'11/13/2026 25. De' -> ('11/13/2026', '25. De'); no date -> (None, s)"""
    s = s.strip()
    if parse_date_str(s):
        return s, ""
    m = RX_START.match(s)
    if m and parse_date_str(m[1]):
        return m[1], s[m.end():].strip()
    return None, s


def convert_dates(columns, rows, notes):
    ncol = len(columns)
    # 1) which columns are date columns (>= half of the non-empty cells start with a date)
    date_cols = []
    for c in range(ncol):
        vals = [r[c] for r in rows if r[c].strip()]
        hits = sum(1 for v in vals if split_leading_date(v)[0])
        if len(vals) >= 2 and hits >= max(2, 0.5 * len(vals)):
            date_cols.append(c)
    if not date_cols:
        return []
    # 2) text that spilled into a date column (PDF overflow) belongs to the next column
    spilled = 0
    for r in rows:
        for c in date_cols:
            if not r[c].strip():
                continue
            d, rest = split_leading_date(r[c])
            if (d is None or rest) and c + 1 < ncol and (c + 1) not in date_cols:
                r[c] = d or ""
                r[c + 1] = rest + r[c + 1]
                spilled += 1
    if spilled:
        notes.append(f"{spilled} cells had text overflowing from a neighbouring column and were merged back; please check the last columns.")
    # 3) month-first or day-first? decided by the whole file
    nums = [parse_date_str(r[c]) for r in rows for c in date_cols if r[c].strip()]
    nums = [p for p in nums if p and p[0] == "num"]
    day_first = any(p[1] > 12 for p in nums)
    month_first = any(p[2] > 12 for p in nums)
    if nums and not day_first and not month_first:
        notes.append("Dates like 5/8/2026 are ambiguous; assumed month/day/year. Check them.")
    default_day_first = day_first and not month_first
    years = Counter(p[3] for r in rows for c in date_cols if (p := parse_date_str(r[c])) and p[3])
    year0 = years.most_common(1)[0][0] if years else datetime.now().year
    bad, noyear = 0, 0
    for ri, r in enumerate(rows, 1):
        for c in date_cols:
            v = r[c].strip()
            if not v:
                continue
            p = parse_date_str(v)
            try:
                if p is None:
                    raise ValueError
                if p[0] == "iso":
                    dt = datetime(p[1], p[2], p[3])
                elif p[0] == "num":
                    a, b, y = p[1], p[2], p[3]
                    if a > 12:
                        d, m = a, b
                    elif b > 12:
                        m, d = a, b
                    else:
                        d, m = (a, b) if default_day_first else (b, a)
                    dt = datetime(y, m, d)
                else:
                    dt = datetime(p[3] or year0, p[2], p[1])
                    if p[3] is None:
                        noyear += 1
                r[c] = dt.strftime("%Y-%m-%d")
            except ValueError:
                bad += 1
                notes.append(f"Row {ri}: could not read date '{v}', left as text.")
    if noyear:
        notes.append(f"{noyear} dates had no year (e.g. '5 Aug'); used {year0}.")
    return date_cols


# ----------------------------------------------------------------------------
# Table building
# ----------------------------------------------------------------------------
def clean(v):
    return re.sub(r"[ \t]+", " ", str(v or "").replace("\n", " ")).strip()


def strip_trailing_dup_columns(columns, rows):
    """Header like [..., 'Link', 'Column 1'] (repeated name) -> overflow columns merged into the last real one."""
    n, seen, first_dup = len(columns), set(), None
    for i, c in enumerate(columns):
        k = c.strip().lower()
        if first_dup is None and (not k or k in seen):
            first_dup = i
        elif first_dup is not None and k and k not in seen:
            first_dup = None
        seen.add(k)
    if first_dup is None or first_dup < 2:
        return columns, rows
    for r in rows:
        r[first_dup - 1] += "".join(r[first_dup:])
    return columns[:first_dup], [r[:first_dup] for r in rows]


def finalize(columns, rows, method, notes):
    columns = [clean(c) for c in columns]
    ncol = len(columns)
    rows = [([clean(c) for c in r] + [""] * ncol)[:ncol] for r in rows]
    rows = [r for r in rows if any(r)]
    columns, rows = strip_trailing_dup_columns(columns, rows)
    keep = [i for i in range(len(columns)) if columns[i] or any(r[i] for r in rows)]
    columns, rows = [columns[i] for i in keep], [[r[i] for i in keep] for r in rows]
    for i, c in enumerate(columns):
        if not c:
            columns[i] = f"Column {i+1}"
    date_cols = convert_dates(columns, rows, notes)
    return {"columns": columns, "rows": rows, "date_cols": date_cols, "notes": notes, "method": method}


def tables_from_pdf(pdf):
    columns, rows = None, []
    for page in pdf.pages:
        for table in page.extract_tables():
            for r in table:
                r = [clean(c) for c in r]
                if not any(r):
                    continue
                if columns is None:
                    columns = r
                elif [x.lower() for x in r] != [x.lower() for x in columns]:
                    rows.append(r)
    return columns, rows


def grid_from_boxes(boxes):
    """boxes: (x0, x1, top, bottom, text). Rebuild rows/columns from positions."""
    if not boxes:
        return None
    h = median(b[3] - b[2] for b in boxes) or 10
    lines = []
    for b in sorted(boxes, key=lambda b: (b[2] + b[3]) / 2):
        cy = (b[2] + b[3]) / 2
        if lines and abs(cy - lines[-1]["cy"]) < h * 0.6:
            L = lines[-1]
            L["items"].append(b)
            L["cy"] = (L["cy"] * (len(L["items"]) - 1) + cy) / len(L["items"])
        else:
            lines.append({"cy": cy, "items": [b]})
    width = int(max(b[1] for b in boxes)) + 2
    cover = [0] * (width + 1)
    for L in lines:
        marked = set()
        for b in L["items"]:
            marked.update(range(int(b[0]), int(b[1]) + 1))
        for x in marked:
            cover[x] += 1
    thresh = max(1, int(0.03 * len(lines)))
    min_gap = max(3, int(h * 0.8))
    bounds, run = [], 0
    for x in range(width + 1):
        if cover[x] <= thresh:
            run += 1
        else:
            if run >= min_gap and x - run > 0:
                bounds.append(x - run // 2)
            run = 0
    def col_of(cx):
        return sum(1 for bd in bounds if cx > bd)
    ncol = len(bounds) + 1
    if ncol > 30:
        return None
    rows = []
    for L in lines:
        cells = [[] for _ in range(ncol)]
        for b in sorted(L["items"], key=lambda b: b[0]):
            cells[col_of((b[0] + b[1]) / 2)].append(b[4])
        rows.append([" ".join(c) for c in cells])
    # merge continuation lines (empty first cell) when the first column is normally filled
    if ncol > 1 and sum(1 for r in rows if r[0]) >= 0.7 * len(rows):
        merged = []
        for r in rows:
            if merged and not r[0]:
                merged[-1] = [(a + " " + b).strip() for a, b in zip(merged[-1], r)]
            else:
                merged.append(r)
        rows = merged
    return rows[0], rows[1:]


_ocr = None


def ocr_boxes(img, y_off=0):
    global _ocr
    try:
        from rapidocr_onnxruntime import RapidOCR
        import numpy as np
    except ImportError:
        raise RuntimeError("This looks like a scan or photo. Install OCR once with:  pip install rapidocr-onnxruntime")
    if _ocr is None:
        _ocr = RapidOCR()
    res, _ = _ocr(np.array(img.convert("RGB")))
    out = []
    for box, text, _score in (res or []):
        xs, ys = [p[0] for p in box], [p[1] for p in box]
        out.append((min(xs), max(xs), min(ys) + y_off, max(ys) + y_off, text))
    return out


def drop_repeated_header(header, rows):
    h = [x.lower() for x in header]
    return [r for r in rows if [x.lower() for x in r] != h]


def convert(data, filename, source=None):
    """-> table. `source`, if given, receives the extracted text for this request only; nothing is stored."""
    source = {} if source is None else source
    import pdfplumber
    from PIL import Image
    notes = []
    name = filename.lower()
    if name.endswith(IMG_EXT):
        boxes = ocr_boxes(Image.open(io.BytesIO(data)))
        source["ocr_lines"] = boxes
        g = grid_from_boxes(boxes)
        if not g:
            raise RuntimeError("No text found in the image.")
        notes.append("Read with OCR: please double-check numbers and spelling.")
        return finalize(g[0], g[1], "OCR (image)", notes)
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        text_chars = sum(len(p.chars) for p in pdf.pages)
        source["pages_text"] = [p.extract_text() or "" for p in pdf.pages]
        if text_chars > 20:
            cols, rows = tables_from_pdf(pdf)
            if cols and len(cols) >= 2 and rows:
                return finalize(cols, rows, "PDF tables", notes)
            boxes, off = [], 0
            for p in pdf.pages:
                for w in p.extract_words(use_text_flow=False, keep_blank_chars=False):
                    boxes.append((w["x0"], w["x1"], w["top"] + off, w["bottom"] + off, w["text"]))
                off += float(p.height) + 20
            g = grid_from_boxes(boxes)
            if g:
                notes.append("No ruled table found; columns were rebuilt from text positions. Check the layout.")
                return finalize(g[0], drop_repeated_header(g[0], g[1]), "PDF text positions", notes)
            raise RuntimeError("Could not find a table in this PDF.")
        boxes, off = [], 0
        for p in pdf.pages:
            img = p.to_image(resolution=200).original
            boxes += ocr_boxes(img, off)
            off += img.height + 40
        source["ocr_lines"] = boxes
        g = grid_from_boxes(boxes)
        if not g:
            raise RuntimeError("No text found (even with OCR).")
        notes.append("Scanned PDF read with OCR: please double-check numbers and spelling.")
        return finalize(g[0], drop_repeated_header(g[0], g[1]), "OCR (scanned PDF)", notes)


# ----------------------------------------------------------------------------
# Optional local AI (Ollama)
# ----------------------------------------------------------------------------
def ollama_models():
    try:
        with urllib.request.urlopen(OLLAMA + "/api/tags", timeout=2) as r:
            return [m["name"] for m in json.load(r).get("models", [])]
    except Exception:
        return None


def ollama_json(model, prompt):
    body = json.dumps({"model": model, "prompt": prompt, "stream": False, "format": "json",
                       "options": {"temperature": 0, "num_ctx": 8192}}).encode()
    req = urllib.request.Request(OLLAMA + "/api/generate", data=body, headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=1800) as r:
        return json.loads(json.load(r)["response"])


AI_PROMPT = """Turn the text below (extracted from a PDF) into a table.
Rules: copy text exactly as written, never invent data, leave a cell "" if unknown.
A record that wraps over several lines is ONE row. Skip repeated header rows.
Keep dates exactly as written.
Reply with JSON only: {{"columns": [...], "rows": [[...], ...]}}
{extra}
TEXT:
{text}
"""


def ai_reread(model, data, filename):
    if not data:
        raise RuntimeError("Choose the file again to re-read it.")
    source = {}
    try:
        convert(data, filename, source)
    except RuntimeError:
        if not source:  # nothing could be read; a failed table layout is fine, the model gets the text
            raise
    if any(source.get("pages_text", [])):
        text = "\n".join(source["pages_text"])
    else:
        g = grid_from_boxes(source.get("ocr_lines", []))
        text = "\n".join(" | ".join(r) for r in ([g[0]] + g[1])) if g else ""
    lines, chunks, cur = text.split("\n"), [], ""
    for ln in lines:
        if len(cur) + len(ln) > 3000 and cur:
            chunks.append(cur)
            cur = ""
        cur += ln + "\n"
    if cur.strip():
        chunks.append(cur)
    columns, rows = None, []
    for ch in chunks:
        extra = f"The columns are: {json.dumps(columns)}. Use exactly these columns." if columns else ""
        res = ollama_json(model, AI_PROMPT.format(extra=extra, text=ch))
        if not isinstance(res, dict) or not isinstance(res.get("rows"), list):
            raise RuntimeError("The local model returned an unexpected answer. Try a bigger model.")
        if columns is None:
            columns = [str(c) for c in res.get("columns", [])]
            if not columns:
                raise RuntimeError("The local model did not return column names.")
        rows += [[str(x) for x in r] for r in res["rows"] if isinstance(r, list)]
    notes = [f"Re-read by local AI model '{model}'. Small models can make mistakes: check every row."]
    return finalize(columns, rows, f"Local AI ({model})", notes)


# ----------------------------------------------------------------------------
# PDF fonts and spreadsheet safety
# ----------------------------------------------------------------------------
_PDF_FONT_CACHE = None
_PDF_FONT_CSS_CACHE = None


def pdf_font_faces():
    global _PDF_FONT_CACHE
    if _PDF_FONT_CACHE is not None:
        return _PDF_FONT_CACHE
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    windows_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    dejavu = "/usr/share/fonts/truetype/dejavu/DejaVuSans"
    mac_fonts = "/System/Library/Fonts/Supplemental"
    # (family, regular, bold, italic, bold italic)
    candidates = [
        ("Sans", *(os.path.join(windows_fonts, f"segoeui{suffix}.ttf") for suffix in ("", "b", "i", "z"))),
        ("CJK", os.path.join(windows_fonts, "msyh.ttc"), os.path.join(windows_fonts, "msyhbd.ttc"), None, None),
        ("Sans", f"{mac_fonts}/Arial.ttf", f"{mac_fonts}/Arial Bold.ttf", f"{mac_fonts}/Arial Italic.ttf", f"{mac_fonts}/Arial Bold Italic.ttf"),
        ("CJK", f"{mac_fonts}/Songti.ttc", None, None, None),
        ("Unicode", f"{mac_fonts}/Arial Unicode.ttf", None, None, None),
        ("Sans", f"{dejavu}.ttf", f"{dejavu}-Bold.ttf", f"{dejavu}-Oblique.ttf", f"{dejavu}-BoldOblique.ttf"),
        ("CJK", "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", None, None, None),
        ("Unicode", "/Library/Fonts/Arial Unicode.ttf", None, None, None),
    ]
    faces = {}
    normal_name, bold_name = "Helvetica", "Helvetica-Bold"
    for key, normal_path, *style_paths in candidates:
        name = f"Qilvestoir{key}"
        if name in faces or not os.path.isfile(normal_path):
            continue

        def register(suffix, path, fallback):
            if not path or not os.path.isfile(path):
                return fallback
            pdfmetrics.registerFont(TTFont(name + suffix, path, subfontIndex=0))
            return name + suffix

        try:
            pdfmetrics.registerFont(TTFont(name, normal_path, subfontIndex=0))
            bold = register("Bold", style_paths[0], name)
            italic = register("Italic", style_paths[1], name)
            bold_italic = register("BoldItalic", style_paths[2], bold)
            pdfmetrics.registerFontFamily(name, normal=name, bold=bold, italic=italic, boldItalic=bold_italic)
        except Exception:
            continue
        faces[name] = pdfmetrics.getFont(name).face.charToGlyph
        if bold != name:
            faces[bold] = pdfmetrics.getFont(bold).face.charToGlyph
        if normal_name == "Helvetica":
            normal_name, bold_name = name, bold
    _PDF_FONT_CACHE = normal_name, bold_name, faces
    return _PDF_FONT_CACHE


def embedded_pdf_font_css():
    global _PDF_FONT_CSS_CACHE
    if _PDF_FONT_CSS_CACHE is not None:
        return _PDF_FONT_CSS_CACHE
    windows_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    mac_fonts = "/System/Library/Fonts/Supplemental"
    candidates = [
        (os.path.join(windows_fonts, "segoeui.ttf"), os.path.join(windows_fonts, "segoeuib.ttf")),
        (f"{mac_fonts}/Arial.ttf", f"{mac_fonts}/Arial Bold.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        (f"{mac_fonts}/Arial Unicode.ttf", None),
        ("/Library/Fonts/Arial Unicode.ttf", None),
    ]
    for normal_path, bold_path in candidates:
        if not os.path.isfile(normal_path) or os.path.getsize(normal_path) > MAX_EMBEDDED_FONT_BYTES:
            continue
        with open(normal_path, "rb") as font_file:
            normal_data = base64.b64encode(font_file.read()).decode("ascii")
        if bold_path and os.path.isfile(bold_path) and os.path.getsize(bold_path) <= MAX_EMBEDDED_FONT_BYTES:
            with open(bold_path, "rb") as font_file:
                bold_data = base64.b64encode(font_file.read()).decode("ascii")
        else:
            bold_data = normal_data
        _PDF_FONT_CSS_CACHE = (
            f"@font-face{{font-family:QilvestoirHtml;src:url(data:font/ttf;base64,{normal_data});font-weight:normal}}"
            f"@font-face{{font-family:QilvestoirHtml;src:url(data:font/ttf;base64,{bold_data});font-weight:bold}}"
        )
        break
    if _PDF_FONT_CSS_CACHE is None:
        _PDF_FONT_CSS_CACHE = ""
    return _PDF_FONT_CSS_CACHE


def reportlab_text(value, font_name=None):
    normal_name, _, faces = pdf_font_faces()
    font_name = font_name or normal_name
    default_face = faces.get(font_name)
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(value or ""))
    output = []
    for part in re.split(r"(\n)", text):
        if part == "\n":
            output.append("<br/>")
            continue
        run, run_font = [], None
        for char in part:
            chosen = None
            if default_face is None or ord(char) not in default_face:
                chosen = next((name for name, glyphs in faces.items() if ord(char) in glyphs), None)
                if chosen is None and default_face is not None:
                    char = "?"
            if chosen != run_font:
                if run:
                    escaped = html.escape("".join(run))
                    output.append(f'<font name="{run_font}">{escaped}</font>' if run_font else escaped)
                run, run_font = [], chosen
            run.append(char)
        if run:
            escaped = html.escape("".join(run))
            output.append(f'<font name="{run_font}">{escaped}</font>' if run_font else escaped)
    return "".join(output)


CJK_CHARS = re.compile("[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]")
RTL_CHARS = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")


def rtl_lines(text, font_name, font_size, width):
    """-> (lines in drawing order, is the paragraph right-to-left).

    ReportLab only draws left to right, so Arabic is shaped, wrapped in reading
    order first, and only then reordered line by line.
    """
    import unicodedata
    from arabic_reshaper import ArabicReshaper
    from bidi.algorithm import get_display
    from reportlab.pdfbase.pdfmetrics import stringWidth

    first_strong = next((kind for kind in map(unicodedata.bidirectional, text) if kind in ("L", "R", "AL")), "L")
    direction = "L" if first_strong == "L" else "R"
    reshaper = ArabicReshaper({"delete_harakat": False})
    lines = []
    for paragraph in text.split("\n"):
        current = ""
        for word in reshaper.reshape(paragraph).split():
            candidate = f"{current} {word}" if current else word
            if current and stringWidth(candidate, font_name, font_size) > width:
                lines.append(current)
                current = word
            else:
                current = candidate
        lines.append(current)
    return [get_display(line, base_dir=direction) for line in lines], direction == "R"


def text_paragraph(value, style, width):
    """A ReportLab paragraph for plain text in any writing direction."""
    from reportlab.lib.enums import TA_RIGHT
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph

    text = str(value or "")
    if not RTL_CHARS.search(text):
        return Paragraph(reportlab_text(text, style.fontName), style)
    lines, right_to_left = rtl_lines(text, style.fontName, style.fontSize, width * 0.96)
    if right_to_left:
        style = ParagraphStyle(f"{style.name}RTL", parent=style, alignment=TA_RIGHT)
    return Paragraph("<br/>".join(reportlab_text(line, style.fontName) for line in lines), style)


def spreadsheet_text(value):
    if value is None:
        return ""
    text = str(value)
    if re.match(r"^\s*[=+\-@\t\r]", text) and not re.match(
        r"^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\s*$", text
    ):
        return "'" + text
    return text


# ----------------------------------------------------------------------------
# Excel output
# ----------------------------------------------------------------------------
# "1,234.5" style and "1.234,5" style. A grouped number never starts with 0.
NUMBER_STYLES = {
    "us": (re.compile(r"-?(?:[1-9]\d{0,2}(?:,\d{3})+|\d+)(?:\.\d+)?"), ",", "."),
    "eu": (re.compile(r"-?(?:[1-9]\d{0,2}(?:\.\d{3})+|\d+)(?:,\d+)?"), ".", ","),
}
# "1,250" or "1.250": thousands in one style, decimals in the other.
AMBIGUOUS_NUMBER = re.compile(r"-?[1-9]\d{0,2}[.,]\d{3}")


def number_evidence(values):
    """The number styles that these values can only be explained by."""
    found = set()
    for value in values:
        matches = [style for style, (pattern, _, _) in NUMBER_STYLES.items() if pattern.fullmatch(value)]
        if len(matches) == 1 and not AMBIGUOUS_NUMBER.fullmatch(value):
            found.add(matches[0])
    return found


def column_number_style(values, table_evidence):
    """-> "us", "eu", "int" (only plain integers are safe) or None (leave the column as text)."""
    # Codes with leading zeros and very long IDs would be damaged as numbers.
    if any(re.match(r"-?0\d", value) or (re.fullmatch(r"-?\d+", value) and len(value.lstrip("-")) > 15)
           for value in values):
        return None
    evidence = number_evidence(values)
    if not evidence:
        evidence = table_evidence
        if len(evidence) != 1:
            return None if any(AMBIGUOUS_NUMBER.fullmatch(value) for value in values) else "int"
    return next(iter(evidence)) if len(evidence) == 1 else None


def parse_number(value, style):
    """-> (int or float, Excel number format), or None to keep the text."""
    if style is None:
        return None
    if style == "int":
        return (int(value), "General") if re.fullmatch(r"-?\d{1,15}", value) else None
    pattern, group, point = NUMBER_STYLES[style]
    if not pattern.fullmatch(value) or sum(char.isdigit() for char in value) > 15:
        return None
    whole, _, fraction = value.partition(point)
    plain = whole.replace(group, "") + (f".{fraction}" if fraction else "")
    grouped = group in whole
    if not grouped and not fraction:
        return int(plain), "General"
    number_format = ("#,##0" if grouped else "0") + (f".{'0' * len(fraction)}" if fraction else "")
    return (float(plain) if fraction else int(plain)), number_format


def build_xlsx(columns, rows, date_cols):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ncol = len(columns)
    values = [[r[c] for r in rows if c < len(r) and r[c]] for c in range(ncol)]
    table_evidence = set().union(*[number_evidence(values[c]) for c in range(ncol) if c not in date_cols])
    styles = [None if c in date_cols else column_number_style(values[c], table_evidence) for c in range(ncol)]
    number_formats = {}  # (row, column) -> format, for the cells written as numbers
    ws.append(columns)
    for row_number, r in enumerate(rows, 2):
        out = []
        for c in range(ncol):
            v = r[c] if c < len(r) else ""
            if v == "":
                out.append(None)
            elif c in date_cols:
                try:
                    out.append(datetime.strptime(v, "%Y-%m-%d"))
                except ValueError:
                    out.append(v)
            elif number := parse_number(v, styles[c]):
                out.append(number[0])
                number_formats[row_number, c + 1] = number[1]
            else:
                out.append(v)
        ws.append(out)
    side = Side(style="thin", color="BFBFBF")
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            cell.font = Font(name="Arial", size=10)
            cell.border = Border(left=side, right=side, top=side, bottom=side)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in ws[1]:
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c in range(ncol):
        L = get_column_letter(c + 1)
        longest = max((len(str(value)) for value in [columns[c], *values[c]]), default=8)
        ws.column_dimensions[L].width = min(max(longest + 2, 10), 50)
        if c in date_cols:
            for row in ws.iter_rows(min_row=2, min_col=c + 1, max_col=c + 1):
                row[0].number_format = "d mmm yyyy"
                row[0].alignment = Alignment(horizontal="center", vertical="top")
    for (row_number, column), number_format in number_formats.items():
        ws.cell(row_number, column).number_format = number_format
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Word output
# ----------------------------------------------------------------------------
def lines_from_boxes(boxes):
    """boxes (x0, x1, top, bottom, text) -> text lines in reading order: (top, bottom, x0, x1, text)."""
    if not boxes:
        return []
    h = median(b[3] - b[2] for b in boxes) or 10
    lines = []
    for b in sorted(boxes, key=lambda b: (b[2] + b[3]) / 2):
        cy = (b[2] + b[3]) / 2
        if lines and abs(cy - lines[-1]["cy"]) < h * 0.6:
            L = lines[-1]
            L["items"].append(b)
            L["cy"] = (L["cy"] * (len(L["items"]) - 1) + cy) / len(L["items"])
        else:
            lines.append({"cy": cy, "items": [b]})
    out = []
    for L in lines:
        items = sorted(L["items"], key=lambda b: b[0])
        out.append((min(b[2] for b in items), max(b[3] for b in items),
                    items[0][0], max(b[1] for b in items), " ".join(b[4] for b in items)))
    return out


def paragraphs_from_lines(lines):
    """Join wrapped lines into paragraphs: a line continues the previous one only when the
    previous line ran (almost) to the right margin and the vertical gap is small."""
    if not lines:
        return []
    h = median(l[1] - l[0] for l in lines) or 10
    left, right = min(l[2] for l in lines), max(l[3] for l in lines)
    paras, cur, prev = [], [], None
    for top, bottom, x0, x1, text in lines:
        if cur and not (top - prev[1] < h * 0.8 and prev[3] - left >= 0.85 * (right - left)):
            paras.append(" ".join(cur))
            cur = []
        cur.append(text)
        prev = (top, bottom, x0, x1)
    if cur:
        paras.append(" ".join(cur))
    return paras


def docx_from_pages(pages):
    """pages: list of list of paragraph strings -> .docx bytes (basic, text only)."""
    from docx import Document
    doc = Document()
    for i, paras in enumerate(pages):
        if i:
            doc.add_page_break()
        for t in paras:
            doc.add_paragraph(t)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def docx_via_pdf2docx(Converter, data):
    tmp = tempfile.mkdtemp(prefix="pdf2docx_")
    try:
        src, dst = os.path.join(tmp, "in.pdf"), os.path.join(tmp, "out.docx")
        with open(src, "wb") as f:
            f.write(data)
        cv = Converter(src)
        try:
            cv.convert(dst)
        finally:
            cv.close()
        with open(dst, "rb") as f:
            return f.read()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def pdf_to_docx(data):
    """-> (docx bytes, method text, page count)"""
    import pdfplumber
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        n = len(pdf.pages)
        has_text = sum(len(p.chars) for p in pdf.pages) > 20
        pages, note = [], ""
        if has_text:
            try:
                from pdf2docx import Converter
            except ImportError:
                Converter = None
                note = "pdf2docx not installed (pip install pdf2docx for better layout)"
            if Converter:
                try:
                    return docx_via_pdf2docx(Converter, data), "pdf2docx (keeps layout, tables and images)", n
                except Exception as e:  # fall back to the basic converter
                    note = f"pdf2docx failed ({type(e).__name__}); used basic converter"
            for p in pdf.pages:
                boxes = [(w["x0"], w["x1"], w["top"], w["bottom"], w["text"])
                         for w in p.extract_words(use_text_flow=False, keep_blank_chars=False)]
                pages.append(paragraphs_from_lines(lines_from_boxes(boxes)))
            method = "Basic text converter: " + note
        else:
            for p in pdf.pages:
                img = p.to_image(resolution=200).original
                pages.append(paragraphs_from_lines(lines_from_boxes(ocr_boxes(img))))
            method = "OCR (scanned PDF): text only, please proofread"
    if not any(pages):
        raise RuntimeError("No text found in this PDF.")
    return docx_from_pages(pages), method, n


# ----------------------------------------------------------------------------
# JPEG output
# ----------------------------------------------------------------------------
def pdf_to_jpegs(data, filename, dpi):
    """-> (bytes, mime, page count). One page = a .jpg; several pages = a .zip of .jpg files."""
    import pdfplumber
    dpi = min(max(int(dpi), 50), 400)
    base = output_stem(filename)

    def render(page):
        img = page.to_image(resolution=dpi).original.convert("RGB")
        b = io.BytesIO()
        img.save(b, "JPEG", quality=90, optimize=True, dpi=(dpi, dpi))
        return b.getvalue()

    with pdfplumber.open(io.BytesIO(data)) as pdf:
        n = len(pdf.pages)
        if n == 0:
            raise RuntimeError("This PDF has no pages.")
        if n == 1:
            return render(pdf.pages[0]), "image/jpeg", 1
        buf, pad = io.BytesIO(), max(2, len(str(n)))
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as z:  # JPEGs do not compress further
            for i, page in enumerate(pdf.pages, 1):
                z.writestr(f"{base}_page-{i:0{pad}d}.jpg", render(page))
        return buf.getvalue(), "application/zip", n


def pdf_to_pngs(data, filename, dpi):
    import pypdfium2 as pdfium

    dpi = min(max(int(dpi), 50), 400)
    base = output_stem(filename)
    pdf = pdfium.PdfDocument(data)
    if len(pdf) == 0:
        raise RuntimeError("This PDF has no pages.")

    def render(page):
        image = page.render(scale=dpi / 72).to_pil().convert("RGB")
        buf = io.BytesIO()
        image.save(buf, "PNG", optimize=True, dpi=(dpi, dpi))
        return buf.getvalue()

    if len(pdf) == 1:
        return render(pdf[0]), "image/png", 1
    buf, pad = io.BytesIO(), max(2, len(str(len(pdf))))
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as archive:
        for index, page in enumerate(pdf, 1):
            archive.writestr(f"{base}_page-{index:0{pad}d}.png", render(page))
    return buf.getvalue(), "application/zip", len(pdf)


def pdf_page_images(data, dpi):
    import pypdfium2 as pdfium

    dpi = min(max(int(dpi), 50), 400)
    pdf = pdfium.PdfDocument(data)
    try:
        if len(pdf) == 0:
            raise RuntimeError("This PDF has no pages.")
        for page in pdf:
            yield page.render(scale=dpi / 72).to_pil()
    finally:
        pdf.close()


def pdf_to_tiffs(data, filename, dpi):
    dpi = min(max(int(dpi), 50), 400)
    images = list(pdf_page_images(data, dpi))
    output = io.BytesIO()
    images[0].save(
        output, "TIFF", save_all=True, append_images=images[1:],
        compression="tiff_lzw", dpi=(int(dpi), int(dpi)),
    )
    return output.getvalue(), "image/tiff", len(images)


def pdf_to_bmps(data, filename, dpi):
    dpi = min(max(int(dpi), 50), 400)
    base = output_stem(filename)
    images = list(pdf_page_images(data, dpi))
    if len(images) == 1:
        output = io.BytesIO()
        images[0].save(output, "BMP")
        return output.getvalue(), "image/bmp", 1
    output, pad = io.BytesIO(), max(2, len(str(len(images))))
    with zipfile.ZipFile(output, "w", zipfile.ZIP_STORED) as archive:
        for index, image in enumerate(images, 1):
            page_output = io.BytesIO()
            image.save(page_output, "BMP")
            archive.writestr(f"{base}_page-{index:0{pad}d}.bmp", page_output.getvalue())
    return output.getvalue(), "application/zip", len(images)


def pdf_to_pptx(data):
    import pypdfium2 as pdfium
    from pptx import Presentation
    from pptx.util import Inches

    pdf = pdfium.PdfDocument(data)
    if len(pdf) == 0:
        raise RuntimeError("This PDF has no pages.")
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    blank = presentation.slide_layouts[6]
    for page in pdf:
        slide = presentation.slides.add_slide(blank)
        width, height = page.get_size()
        page_width, page_height = Inches(width / 72), Inches(height / 72)
        scale = min(presentation.slide_width / page_width, presentation.slide_height / page_height)
        picture_width, picture_height = int(page_width * scale), int(page_height * scale)
        image = page.render(scale=2).to_pil()
        buf = io.BytesIO()
        image.save(buf, "PNG", optimize=True)
        buf.seek(0)
        slide.shapes.add_picture(
            buf,
            (presentation.slide_width - picture_width) // 2,
            (presentation.slide_height - picture_height) // 2,
            width=picture_width,
            height=picture_height,
        )
        text = page.get_textpage().get_text_range().strip()
        if text:
            slide.notes_slide.notes_text_frame.text = text
    output = io.BytesIO()
    presentation.save(output)
    return output.getvalue(), len(presentation.slides)


def pdf_page_texts(data):
    import pdfplumber

    with pdfplumber.open(io.BytesIO(data)) as pdf:
        texts = [page.extract_text() or "" for page in pdf.pages]
        has_text = any(text.strip() for text in texts)
        used_ocr = False
        for index, page in enumerate(pdf.pages):
            # A page without text is a scan if it holds a picture (or if nothing in the file has text).
            if texts[index].strip() or (has_text and not page.images):
                continue
            try:
                boxes = ocr_boxes(page.to_image(resolution=200).original)
            except RuntimeError:  # OCR not installed: still return the pages that do have text
                if has_text:
                    break
                raise
            texts[index] = "\n".join(line[4] for line in lines_from_boxes(boxes)).strip()
            used_ocr = used_ocr or bool(texts[index])
    if not any(text.strip() for text in texts):
        raise RuntimeError("No text found. For scans, install rapidocr-onnxruntime and try again.")
    ocr_method = "PDF text extraction, with OCR for scanned pages" if has_text else "OCR text extraction"
    method = ocr_method if used_ocr else "PDF text extraction"
    return texts, method


def pdf_to_text(data):
    texts, method = pdf_page_texts(data)
    body = "\n\n".join(f"--- Page {index} ---\n{text}" for index, text in enumerate(texts, 1))
    return body.encode("utf-8"), method, len(texts)


def pdf_to_html(data, filename):
    texts, method = pdf_page_texts(data)
    title = html.escape(output_stem(filename))
    pages = []
    for index, text in enumerate(texts, 1):
        safe_text = html.escape(text)
        pages.append(f'<section class="page"><h2>Page {index}</h2><div class="text">{safe_text}</div></section>')
    document = f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<style>
body{{max-width:900px;margin:40px auto;padding:0 24px;color:#1d1d1f;background:#fff;font:16px/1.65 system-ui,-apple-system,Segoe UI,sans-serif}}
h1{{font-size:32px;letter-spacing:-.035em}}h2{{margin-top:40px;font-size:18px;color:#6e6e73}}.page{{padding-bottom:24px;border-bottom:1px solid #e5e5ea}}
.text{{white-space:pre-wrap;overflow-wrap:anywhere}}
</style></head><body><h1>{title}</h1>{''.join(pages)}</body></html>"""
    return document.encode("utf-8"), method, len(texts)


def pdf_to_markdown(data, filename):
    texts, method = pdf_page_texts(data)
    parts = [f"# {output_stem(filename)}", ""]
    for index, text in enumerate(texts, 1):
        parts.extend([f"## Page {index}", "", text.strip(), ""])
    return ("\n".join(parts).rstrip() + "\n").encode("utf-8"), method, len(texts)


def pdf_to_json(data, filename):
    import pdfplumber

    pages = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        metadata = {str(key): str(value) for key, value in (pdf.metadata or {}).items()}
        for page_number, page in enumerate(pdf.pages, 1):
            tables = []
            for table in page.extract_tables():
                tables.append([["" if cell is None else cell for cell in row] for row in table])
            pages.append({
                "page": page_number,
                "width": page.width,
                "height": page.height,
                "text": page.extract_text() or "",
                "tables": tables,
            })
    payload = {
        "source": safe_filename(filename),
        "page_count": len(pages),
        "metadata": metadata,
        "pages": pages,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8"), len(pages)


def table_to_csv(table):
    return matrix_to_csv([table["columns"], *table["rows"]])


def matrix_to_csv(rows):
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    for row in rows:
        writer.writerow([spreadsheet_text(spreadsheet_value(value)) for value in row])
    return output.getvalue().encode("utf-8-sig")


def pdf_to_csv(data, filename):
    table = convert(data, filename)
    return table_to_csv(table), table["method"], len(table["rows"])


def image_pages(source):
    """Every page of a multipage TIFF; other formats give their first frame only."""
    from PIL import ImageSequence

    if source.format == "TIFF":
        yield from ImageSequence.Iterator(source)
    else:
        yield source


def images_to_pdf(files):
    import img2pdf
    from PIL import Image, ImageOps

    pages = []
    for filename, data in files:
        try:
            with Image.open(io.BytesIO(data)) as source:
                for frame in image_pages(source):
                    image = ImageOps.exif_transpose(frame).convert("RGBA")
                    background = Image.new("RGB", image.size, "white")
                    background.paste(image, mask=image.getchannel("A"))
                    dpi = frame.info.get("dpi", (150, 150))
                    if not isinstance(dpi, tuple) or len(dpi) != 2:
                        dpi = (150, 150)
                    dpi = tuple(min(300, max(50, float(value))) for value in dpi)
                    output = io.BytesIO()
                    background.save(output, "JPEG", quality=95, dpi=dpi)
                    pages.append(output.getvalue())
        except Exception as error:
            raise RuntimeError(f"Could not read '{safe_filename(filename)}' as an image.") from error
    return img2pdf.convert(*pages), len(pages)


def convert_images(files, image_format="png", quality=85):
    from PIL import Image, ImageOps

    formats = {
        "png": ("PNG", "png", "image/png"),
        "jpeg": ("JPEG", "jpg", "image/jpeg"),
        "webp": ("WEBP", "webp", "image/webp"),
        "bmp": ("BMP", "bmp", "image/bmp"),
        "tiff": ("TIFF", "tiff", "image/tiff"),
        "ico": ("ICO", "ico", "image/x-icon"),
        "avif": ("AVIF", "avif", "image/avif"),
    }
    image_format = str(image_format or "png").lower()
    if image_format == "jpg":
        image_format = "jpeg"
    if image_format not in formats:
        raise RuntimeError("Choose PNG, JPEG, WebP, AVIF, BMP, TIFF, or ICO output.")
    pillow_format, extension, mime = formats[image_format]
    quality = min(max(int(quality), 30), 100)

    def prepare(frame):
        """One source frame -> (image ready for the target format, save options)."""
        image = ImageOps.exif_transpose(frame)
        if image_format == "ico":  # icons are square and at most 256 px
            square = ImageOps.pad(image.convert("RGBA"), (256, 256), Image.LANCZOS, color=(0, 0, 0, 0))
            return square, {"sizes": [(side, side) for side in (16, 32, 48, 64, 128, 256)]}
        if image_format in ("jpeg", "bmp"):
            if image.mode in ("RGBA", "LA") or "transparency" in image.info:
                rgba = image.convert("RGBA")
                background = Image.new("RGB", rgba.size, "white")
                background.paste(rgba, mask=rgba.getchannel("A"))
                image = background
            elif image_format == "jpeg":
                image = image.convert("RGB")
        options = {}
        if image_format in ("jpeg", "webp", "avif"):
            options["quality"] = quality
        if image_format in ("png", "jpeg"):
            options["optimize"] = True
        if image_format == "tiff":
            options["compression"] = "tiff_lzw"
        dpi = frame.info.get("dpi")
        if isinstance(dpi, tuple) and len(dpi) == 2:
            options["dpi"] = dpi
        return image, options

    def encode(image, options):
        output = io.BytesIO()
        image.save(output, pillow_format, **options)
        return output.getvalue()

    def render(filename, data):
        """-> [(page suffix, bytes)]. TIFF output keeps all pages in one file; others give one file per page."""
        need_image(filename)
        try:
            with Image.open(io.BytesIO(data)) as source:
                if image_format == "tiff":
                    prepared = [prepare(frame.copy()) for frame in image_pages(source)]
                    image, options = prepared[0]
                    if len(prepared) > 1:
                        options.update(save_all=True, append_images=[page for page, _ in prepared[1:]])
                    return [("", encode(image, options))]
                encoded = [encode(*prepare(frame)) for frame in image_pages(source)]
        except RuntimeError:
            raise
        except Exception as error:
            raise RuntimeError(f"Could not read '{safe_filename(filename)}' as an image.") from error
        if len(encoded) == 1:
            return [("", encoded[0])]
        pad = max(2, len(str(len(encoded))))
        return [(f"_page-{number:0{pad}d}", page) for number, page in enumerate(encoded, 1)]

    rendered = [(filename, render(filename, data)) for filename, data in files]
    total = sum(len(outputs) for _, outputs in rendered)
    if total == 1:
        return rendered[0][1][0][1], mime, 1
    output = io.BytesIO()
    stems = Counter(output_stem(filename) for filename, _ in rendered)
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for index, (filename, outputs) in enumerate(rendered, 1):
            base = output_stem(filename)
            if stems[base] > 1:
                base = f"{base}_{index}"
            for suffix, page in outputs:
                archive.writestr(f"{base}{suffix}.{extension}", page)
    return output.getvalue(), "application/zip", total


def decode_document(data):
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    if b"\x00" in data:
        raise RuntimeError("This file does not look like a text document.")
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise RuntimeError("This text file could not be decoded.")


def text_to_pdf(data, filename):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    text = decode_document(data)
    if not text.strip():
        raise RuntimeError("This text file is empty.")
    normal_font, _, _ = pdf_font_faces()
    styles = getSampleStyleSheet()
    body = ParagraphStyle("PlainText", parent=styles["BodyText"], fontName=normal_font,
                          fontSize=10.5, leading=15, spaceAfter=8)
    paragraphs, current = [], []
    for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if line.strip():
            current.append(line)
        elif current:
            paragraphs.append(current)
            current = []
    if current:
        paragraphs.append(current)
    story = []
    for index, lines in enumerate(paragraphs):
        if index:
            story.append(Spacer(1, 4))
        story.append(text_paragraph("\n".join(lines), body, A4[0] - 36 * mm - 12))
    output = io.BytesIO()

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(normal_font, 8)
        canvas.setFillColor(colors.HexColor("#6e6e73"))
        canvas.drawString(18 * mm, 10 * mm, "Created locally with Qilvestoir")
        canvas.drawRightString(A4[0] - 18 * mm, 10 * mm, f"Page {doc.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(output, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=18 * mm, bottomMargin=20 * mm,
                            title=output_stem(filename))
    pdf.build(story, onFirstPage=footer, onLaterPages=footer)
    return output.getvalue()


def offline_html_resource(uri, _rel):
    if re.match(r"^data:(?:image/(?:png|jpe?g|gif|webp|bmp)|font/ttf);base64,[A-Za-z0-9+/=\s]+$", uri or "", re.I):
        return uri
    return ""


def html_to_pdf(data, filename):
    try:
        from xhtml2pdf import pisa
        from xhtml2pdf.config.resources import ResourceAccessPolicy
    except ImportError as error:
        raise RuntimeError("HTML to PDF support is missing. Install requirements.txt and restart.") from error

    source = decode_document(data)
    if not source.strip():
        raise RuntimeError("This HTML file is empty.")
    font_css = embedded_pdf_font_css()
    font_family = "QilvestoirHtml" if font_css else "Helvetica"
    if CJK_CHARS.search(source) and not RTL_CHARS.search(source):  # that font has no Arabic
        _, _, faces = pdf_font_faces()
        if "QilvestoirCJK" in faces:
            from xhtml2pdf.default import DEFAULT_FONT

            # The text font has no CJK glyphs; hand xhtml2pdf the registered font that does.
            DEFAULT_FONT["qilvestoircjk"] = "QilvestoirCJK"
            font_family = "QilvestoirCJK"
    document = f"""<!doctype html><html><head><meta charset="utf-8"><title>{html.escape(output_stem(filename))}</title>
<style>{font_css}
@page{{size:A4;margin:18mm}}
body{{font-family:{font_family};font-size:10.5pt;line-height:1.45;color:#1d1d1f}}
h1,h2,h3,h4,h5,h6{{font-family:{font_family};color:#0b5d3b;line-height:1.2}}
h1{{font-size:24pt}}h2{{font-size:17pt}}h3{{font-size:13pt}}
table{{width:100%;margin:10pt 0}}
th,td{{border:0.5pt solid #bfbfbf;padding:5pt;vertical-align:top}}
th{{background:#e8f2ff}}
img{{max-width:100%}}pre{{white-space:pre-wrap;font-size:8pt}}
</style></head><body>{source}</body></html>"""
    output = io.BytesIO()
    policy = ResourceAccessPolicy.server(
        base_dir=None, allow_remote=False, max_document_bytes=MAX_UPLOAD_BYTES,
    )
    result = pisa.CreatePDF(
        io.BytesIO(document.encode("utf-8")), dest=output, encoding="utf-8",
        link_callback=offline_html_resource, resource_policy=policy,
    )
    if result.err:
        raise RuntimeError("This HTML could not be rendered as a PDF.")
    return output.getvalue()


def markdown_to_pdf(data, filename):
    try:
        import markdown
    except ImportError as error:
        raise RuntimeError("Markdown support is missing. Install requirements.txt and restart.") from error
    source = decode_document(data)
    if not source.strip():
        raise RuntimeError("This Markdown file is empty.")
    fragment = markdown.markdown(source, extensions=["extra", "sane_lists"])
    return html_to_pdf(fragment.encode("utf-8"), filename)


def docx_list_marker(document, paragraph, counters):
    """-> (marker text, indent level) for a bulleted or numbered paragraph, else None."""
    from docx.oxml.ns import qn

    properties = paragraph._p.pPr
    number = properties.numPr if properties is not None else None
    style = paragraph.style
    while number is None and style is not None:
        style_properties = style.element.pPr
        number = style_properties.numPr if style_properties is not None else None
        style = style.base_style
    if number is None or number.numId is None or number.numId.val == 0:
        return None
    list_id, level = number.numId.val, number.ilvl.val if number.ilvl is not None else 0
    # Word's "List Bullet 2" style nests through its own list, so its depth is only in the name.
    nested = re.fullmatch(r"List (?:Bullet|Number) (\d)", paragraph.style.name)
    depth = max(level, int(nested[1]) - 1) if nested else level
    try:
        numbering = document.part.numbering_part.element
    except (KeyError, NotImplementedError):
        return "\u2022", depth
    abstract = numbering.num_having_numId(list_id).abstractNumId.val
    definitions = {}
    for item in numbering.findall(qn("w:abstractNum")):
        if item.get(qn("w:abstractNumId")) != str(abstract):
            continue
        for entry in item.findall(qn("w:lvl")):
            values = {}
            for key in ("numFmt", "lvlText", "start"):
                element = entry.find(qn(f"w:{key}"))
                values[key] = element.get(qn("w:val")) if element is not None else None
            definitions[int(entry.get(qn("w:ilvl")))] = values
    current = definitions.get(level, {})
    if current.get("numFmt") in (None, "bullet"):
        return "\u2022", depth
    if current.get("numFmt") == "none":
        return "", depth
    counts = counters.setdefault(list_id, {})
    counts[level] = counts[level] + 1 if level in counts else int(current.get("start") or 1)
    for deeper in [key for key in counts if key > level]:
        del counts[deeper]

    def label(depth):
        value = counts.get(depth, 1)
        kind = definitions.get(depth, {}).get("numFmt") or "decimal"
        if kind.endswith("Letter"):
            text = chr(ord("a") + (value - 1) % 26)
        elif kind.endswith("Roman"):
            text, rest = "", value
            for amount, numeral in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                                    (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
                count, rest = divmod(rest, amount)
                text += numeral * count
        else:
            return str(value)
        return text.upper() if kind.startswith("upper") else text

    template = current.get("lvlText") or f"%{level + 1}."
    return re.sub(r"%(\d)", lambda match: label(int(match[1]) - 1), template), depth


def docx_picture(document, drawing, max_width, max_height):
    """An inline or floating picture as a flowable, or None if its format cannot be read."""
    from docx.oxml.ns import qn
    from PIL import Image
    from reportlab.platypus import Image as Picture

    blip, extent = drawing.find(".//" + qn("a:blip")), drawing.find(".//" + qn("wp:extent"))
    if blip is None or extent is None:
        return None
    try:
        blob = document.part.related_parts[blip.get(qn("r:embed"))].blob
        output = io.BytesIO()
        with Image.open(io.BytesIO(blob)) as source:
            source.convert("RGBA").save(output, "PNG")
    except Exception:  # linked pictures and vector formats such as EMF are left out
        return None
    width, height = int(extent.get("cx")) / 12700, int(extent.get("cy")) / 12700  # EMU -> points
    if width <= 0 or height <= 0:
        return None
    scale = min(1.0, max_width / width, max_height / height)
    output.seek(0)
    return Picture(output, width * scale, height * scale, hAlign="LEFT")


def docx_paragraph_flowables(document, paragraph, style, width, counters, max_height=680):
    """One Word paragraph -> text and picture flowables, in order."""
    from docx.oxml.ns import qn
    from docx.text.run import Run
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph

    alignment = {1: TA_CENTER, 2: TA_RIGHT}.get(paragraph.alignment)
    if alignment is not None:
        style = ParagraphStyle(f"{style.name}Aligned", parent=style, alignment=alignment)
    marker = docx_list_marker(document, paragraph, counters)
    bullet = None
    if marker:
        bullet, level = marker
        indent = 18 * (level + 1)
        style = ParagraphStyle(f"{style.name}List{level}", parent=style, leftIndent=indent,
                               bulletIndent=indent - 14, bulletFontName=style.fontName,
                               bulletFontSize=style.fontSize, spaceAfter=3)
        width -= indent
    right_to_left = bool(RTL_CHARS.search(paragraph.text))
    flowables, markup = [], []

    def flush():
        nonlocal bullet
        if "".join(markup).strip():
            flowables.append(Paragraph("".join(markup), style, bulletText=bullet))
            bullet = None
        markup.clear()

    # iter() also reaches the runs inside hyperlinks and tracked insertions
    for element in paragraph._p.iter(qn("w:r")):
        run = Run(element, paragraph)
        text = run.text
        if text and not right_to_left:
            piece = reportlab_text(text, style.fontName)
            for tag, own, attribute in (("b", run.bold, "bold"), ("i", run.italic, "italic")):
                inherited = getattr(run.style.font, attribute) if run.style is not None else None
                if own if own is not None else inherited or getattr(paragraph.style.font, attribute):
                    piece = f"<{tag}>{piece}</{tag}>"
            if run.underline:
                piece = f"<u>{piece}</u>"
            markup.append(piece)
        for drawing in element.findall(qn("w:drawing")):
            picture = docx_picture(document, drawing, width, max_height)
            if picture is not None:
                flush()
                flowables.append(picture)
    flush()
    if right_to_left:  # reordering needs the whole paragraph, so inline formatting is not kept
        flowables.insert(0, text_paragraph(paragraph.text, style, width))
    return flowables


def docx_to_pdf(data):
    from docx import Document
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    document = Document(io.BytesIO(data))
    normal_font, bold_font, _ = pdf_font_faces()
    styles = getSampleStyleSheet()
    body = ParagraphStyle("BodyClean", parent=styles["BodyText"], fontName=normal_font, fontSize=10,
                          leading=14, spaceAfter=7, alignment=TA_LEFT)
    heading = ParagraphStyle("HeadingClean", parent=styles["Heading2"], fontName=bold_font,
                             fontSize=15, leading=19, spaceBefore=10, spaceAfter=7, textColor=colors.HexColor("#1d1d1f"))
    title = ParagraphStyle("TitleClean", parent=styles["Title"], fontName=bold_font,
                           fontSize=24, leading=28, spaceAfter=14, textColor=colors.HexColor("#1d1d1f"))
    cell_style = ParagraphStyle("CellClean", parent=body, fontSize=8.5, leading=11, spaceAfter=0)
    frame_width = A4[0] - 36 * mm - 12
    story, counters = [], {}
    for block in document.element.body.iterchildren():
        if block.tag.endswith("}p"):
            paragraph = DocxParagraph(block, document)
            style = title if paragraph.style.name == "Title" else heading if paragraph.style.name.startswith("Heading") else body
            story.extend(docx_paragraph_flowables(document, paragraph, style, frame_width, counters))
        elif block.tag.endswith("}tbl"):
            table = DocxTable(block, document)
            if not table.rows:
                continue
            column_count = max(len(row.cells) for row in table.rows)
            column_width = (A4[0] - 36 * mm) / column_count
            rows = [[[flowable for paragraph in cell.paragraphs for flowable in docx_paragraph_flowables(
                document, paragraph, cell_style, column_width - 10, counters, max_height=600)]
                for cell in row.cells] for row in table.rows]
            rendered = Table(rows, colWidths=[column_width] * column_count, repeatRows=1, hAlign="LEFT")
            rendered.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e8f2ff")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#c7c7cc")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))
            story.extend([rendered, Spacer(1, 8)])
    if not story:
        story.append(Paragraph("This document is empty.", body))
    output = io.BytesIO()

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(normal_font, 8)
        canvas.setFillColor(colors.HexColor("#6e6e73"))
        canvas.drawString(18 * mm, 10 * mm, "Created locally with Qilvestoir")
        canvas.drawRightString(A4[0] - 18 * mm, 10 * mm, f"Page {doc.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(output, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=18 * mm, bottomMargin=20 * mm, title="Converted document")
    pdf.build(story, onFirstPage=footer, onLaterPages=footer)
    return output.getvalue()


def docx_blocks(data):
    from docx import Document
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    document = Document(io.BytesIO(data))
    for block in document.element.body.iterchildren():
        if block.tag.endswith("}p"):
            yield "paragraph", DocxParagraph(block, document)
        elif block.tag.endswith("}tbl"):
            yield "table", DocxTable(block, document)


def docx_to_text(data):
    parts = []
    for kind, block in docx_blocks(data):
        if kind == "paragraph":
            if block.text.strip():
                parts.append(block.text.strip())
        else:
            for row in block.rows:
                parts.append("\t".join(cell.text.strip() for cell in row.cells))
    if not parts:
        raise RuntimeError("This Word document has no text or tables.")
    return ("\n\n".join(parts) + "\n").encode("utf-8")


def docx_to_html(data, filename):
    title = html.escape(output_stem(filename))
    blocks = []
    for kind, block in docx_blocks(data):
        if kind == "paragraph":
            if not block.text.strip():
                continue
            tag = "h2" if block.style.name == "Title" or block.style.name.startswith("Heading") else "p"
            blocks.append(f"<{tag}>{html.escape(block.text).replace(chr(10), '<br/>')}</{tag}>")
        elif block.rows:
            rows = []
            for row in block.rows:
                cells = "".join(f"<td>{html.escape(cell.text).replace(chr(10), '<br/>')}</td>" for cell in row.cells)
                rows.append(f"<tr>{cells}</tr>")
            blocks.append("<table><tbody>" + "".join(rows) + "</tbody></table>")
    if not blocks:
        raise RuntimeError("This Word document has no text or tables.")
    document = f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title><style>
body{{max-width:900px;margin:40px auto;padding:0 24px;color:#1d1d1f;background:#fff;font:16px/1.6 system-ui,-apple-system,Segoe UI,sans-serif}}
h1{{font-size:32px}}h2{{color:#0b5d3b}}table{{border-collapse:collapse;width:100%;margin:20px 0}}
th,td{{border:1px solid #c7c7cc;padding:8px;text-align:left;vertical-align:top}}
</style></head><body><h1>{title}</h1>{''.join(blocks)}</body></html>"""
    return document.encode("utf-8")


def xlsx_to_pdf(data):
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import LongTable, PageBreak, Paragraph, SimpleDocTemplate, Spacer, TableStyle

    workbook = load_workbook(io.BytesIO(data), data_only=True)
    formula_workbook = load_workbook(io.BytesIO(data), data_only=False)
    sheets = []
    for worksheet in workbook.worksheets:
        formula_worksheet = formula_workbook[worksheet.title]
        rows = []
        for row_index, values in enumerate(worksheet.iter_rows(values_only=True), 1):
            row = []
            for column_index, value in enumerate(values, 1):
                if value is None:
                    formula = formula_worksheet.cell(row_index, column_index).value
                    if isinstance(formula, str) and formula.startswith("="):
                        value = formula
                row.append(value)
            while row and row[-1] in (None, ""):
                row.pop()
            if any(value not in (None, "") for value in row):
                rows.append(row)
        if rows:
            sheets.append((worksheet.title, rows))
    workbook.close()
    formula_workbook.close()
    if not sheets:
        raise RuntimeError("This workbook has no visible cell values.")
    max_columns = max(len(row) for _, rows in sheets for row in rows)
    page_size = landscape(A4) if max_columns > 6 else A4
    available_width = page_size[0] - 30 * mm
    normal_font, bold_font, _ = pdf_font_faces()
    cell_style = ParagraphStyle("SheetCell", fontName=normal_font, fontSize=7.5 if max_columns > 8 else 8.5,
                                leading=10, textColor=colors.HexColor("#1d1d1f"))
    heading_style = ParagraphStyle("SheetHeading", parent=cell_style, fontName=bold_font,
                                   fontSize=17, leading=21, spaceAfter=10)
    story = []
    for sheet_index, (sheet_name, rows) in enumerate(sheets):
        if sheet_index:
            story.append(PageBreak())
        story.append(Paragraph(reportlab_text(sheet_name, heading_style.fontName), heading_style))
        column_count = max(len(row) for row in rows)
        padded = [row + [None] * (column_count - len(row)) for row in rows]
        widths = []
        for column in range(column_count):
            longest = max(len(str(row[column] if row[column] is not None else "")) for row in padded)
            widths.append(min(max(longest + 2, 8), 32) * cell_style.fontSize * 0.55 + 8)
        # Fill each block with as many columns as stay readable; repeat the first column as a row label.
        blocks, current = [], []
        for column in range(column_count):
            if current and sum(widths[index] for index in current) + widths[column] > available_width:
                blocks.append(current)
                current = [0]
            current.append(column)
        blocks.append(current)
        for block_index, columns in enumerate(blocks):
            if block_index:
                story.append(Spacer(1, 10))
            if len(blocks) > 1:
                first, last = columns[1 if block_index else 0], columns[-1]
                story.append(Paragraph(f"Columns {get_column_letter(first + 1)} to {get_column_letter(last + 1)}", cell_style))
            scale = available_width / sum(widths[column] for column in columns)
            if len(blocks) > 1:
                scale = min(scale, 1.4)
            col_widths = [widths[column] * scale for column in columns]
            rendered_rows = [[text_paragraph("" if row[column] is None else row[column], cell_style, width - 8)
                              for column, width in zip(columns, col_widths)] for row in padded]
            table = LongTable(rendered_rows, colWidths=col_widths, repeatRows=1, hAlign="LEFT")
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e8f2ff")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f5f5f7")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#c7c7cc")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]))
            story.append(table)
    output = io.BytesIO()

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(normal_font, 8)
        canvas.setFillColor(colors.HexColor("#6e6e73"))
        canvas.drawString(15 * mm, 9 * mm, "Created locally with Qilvestoir")
        canvas.drawRightString(page_size[0] - 15 * mm, 9 * mm, f"Page {doc.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(output, pagesize=page_size, leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=15 * mm, bottomMargin=16 * mm, title="Converted workbook")
    pdf.build(story, onFirstPage=footer, onLaterPages=footer)
    return output.getvalue()


def spreadsheet_value(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    return value


def worksheet_rows(worksheet, formulas):
    """Rows of values. A formula gives its saved result, or its text if the file holds no result."""
    if worksheet.max_row * worksheet.max_column > MAX_SPREADSHEET_CELLS:
        raise RuntimeError("This worksheet is too large. Split it into files under 250,000 cells.")
    rows = []
    for cells, formula_cells in zip(worksheet.iter_rows(), formulas.iter_rows()):
        row = []
        for cell, formula_cell in zip(cells, formula_cells):
            value = cell.value
            # data_type "str" with no value is a formula whose saved result is an empty string.
            if value is None and cell.data_type != "str":
                value = formula_cell.value
            row.append(spreadsheet_value(value))
        while row and row[-1] == "":
            row.pop()
        if any(value != "" for value in row):
            rows.append(row)
    return rows


def workbook_sheets(data):
    """-> [(sheet title, rows)] for every worksheet that has values."""
    from openpyxl import load_workbook

    results = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    formulas = load_workbook(io.BytesIO(data), data_only=False, read_only=True)
    try:
        sheets = [(sheet.title, worksheet_rows(sheet, formulas[sheet.title])) for sheet in results.worksheets]
    finally:
        results.close()
        formulas.close()
    sheets = [(title, rows) for title, rows in sheets if rows]
    if not sheets:
        raise RuntimeError("This workbook has no visible cell values.")
    return sheets


def sheet_filename(value):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", value).strip("._") or "sheet"


def xlsx_to_csv(data, filename):
    sheets = workbook_sheets(data)
    row_count = sum(len(rows) for _, rows in sheets)
    if len(sheets) == 1:
        return matrix_to_csv(sheets[0][1]), "text/csv", row_count
    output, base = io.BytesIO(), output_stem(filename)
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for title, rows in sheets:
            archive.writestr(f"{base}_{sheet_filename(title)}.csv", matrix_to_csv(rows))
    return output.getvalue(), "application/zip", row_count


def xlsx_to_json(data, filename):
    sheets = []
    for title, rows in workbook_sheets(data):
        width = max(len(row) for row in rows)
        sheets.append({
            "name": title,
            "row_count": len(rows),
            "column_count": width,
            "rows": [row + [""] * (width - len(row)) for row in rows],
        })
    payload = {
        "source": safe_filename(filename),
        "sheet_count": len(sheets),
        "sheets": sheets,
    }
    output = json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False).encode("utf-8")
    return output, sum(sheet["row_count"] for sheet in sheets)


def csv_to_xlsx(data):
    text = decode_document(data)
    if not text.strip():
        raise RuntimeError("This CSV file is empty.")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    rows = [row for row in csv.reader(io.StringIO(text), dialect) if any(cell.strip() for cell in row)]
    if not rows:
        raise RuntimeError("This CSV file has no rows.")
    width = max(len(row) for row in rows)
    if len(rows) * width > MAX_SPREADSHEET_CELLS:
        raise RuntimeError("This CSV is too large. Split it into files under 250,000 cells.")
    columns = [(rows[0][index].strip() if index < len(rows[0]) else "") or f"Column {index + 1}"
               for index in range(width)]
    data_rows = [row + [""] * (width - len(row)) for row in rows[1:]]
    return build_xlsx(columns, data_rows, set()), len(data_rows)


def json_to_csv(data):
    try:
        payload = json.loads(decode_document(data))
    except json.JSONDecodeError as error:
        raise RuntimeError("This file is not valid JSON.") from error
    if isinstance(payload, dict):
        payload = [payload]
    if not isinstance(payload, list) or not payload:
        raise RuntimeError("Use a JSON array of objects, such as [{\"name\":\"Ada\"}].")
    if not all(isinstance(item, dict) for item in payload):
        raise RuntimeError("Every item in the JSON array must be an object.")
    columns = list(dict.fromkeys(key for item in payload for key in item))
    if not columns:
        raise RuntimeError("The JSON objects have no fields to export.")

    def cell_value(value):
        if value is None:
            return ""
        if isinstance(value, (dict, list)):
            return json.dumps(value, ensure_ascii=False, separators=(",", ":"))
        return value

    rows = [[cell_value(item.get(column)) for column in columns] for item in payload]
    return matrix_to_csv([columns, *rows]), len(rows)


def merge_pdfs(files):
    from pypdf import PdfReader, PdfWriter

    if len(files) < 2:
        raise RuntimeError("Choose at least two PDF files to merge.")
    writer = PdfWriter()
    for filename, data in files:
        need_pdf(filename)
        writer.append(PdfReader(io.BytesIO(data)))  # brings the bookmarks along
    if not writer.pages:
        raise RuntimeError("The selected PDFs have no pages.")
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(writer.pages)


def extract_pdf_pages(data, spec):
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(io.BytesIO(data))
    selected = parse_page_ranges(spec, len(reader.pages))
    writer = PdfWriter()
    for index in selected:
        writer.add_page(reader.pages[index])
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(selected)


def rotate_pdf(data, degrees):
    from pypdf import PdfReader, PdfWriter

    degrees = int(degrees)
    if degrees not in (90, 180, 270):
        raise RuntimeError("Rotation must be 90, 180, or 270 degrees.")
    reader = PdfReader(io.BytesIO(data))
    writer = PdfWriter(clone_from=reader)
    for page in writer.pages:
        page.rotate(degrees)
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(reader.pages)


def split_pdf(data, filename):
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(io.BytesIO(data))
    if not reader.pages:
        raise RuntimeError("This PDF has no pages.")
    output, base, pad = io.BytesIO(), output_stem(filename), max(2, len(str(len(reader.pages))))
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for index, page in enumerate(reader.pages, 1):
            writer = PdfWriter()
            writer.add_page(page)
            page_output = io.BytesIO()
            writer.write(page_output)
            archive.writestr(f"{base}_page-{index:0{pad}d}.pdf", page_output.getvalue())
    return output.getvalue(), len(reader.pages)


# level -> (resolution cap for pictures, JPEG quality)
COMPRESS_LEVELS = {"light": (200, 85), "recommended": (144, 70), "strong": (96, 50)}


def shrink_pdf_image(image, max_side, quality):
    """Downscale and re-encode one image XObject in place, only when that makes it smaller.

    Only plain 8-bit gray/RGB pictures are touched; masks, CMYK, indexed and
    1-bit scans stay as they are so their appearance cannot change.
    """
    from PIL import Image
    from pypdf.generic import NameObject, NumberObject

    filters = image.get("/Filter")
    filters = [str(item) for item in filters] if isinstance(filters, list) else [str(filters)] if filters else []
    if image.get("/ImageMask") or "/Mask" in image or "/Decode" in image or image.get("/BitsPerComponent") != 8:
        return
    if "/SMask" in image and "/Matte" in image["/SMask"]:
        return
    space = image.get("/ColorSpace")
    space = space.get_object() if space is not None else None
    if space in ("/DeviceRGB", "/DeviceGray"):
        components = 3 if space == "/DeviceRGB" else 1
    elif isinstance(space, list) and space and space[0] == "/ICCBased":
        components = space[1].get_object().get("/N")
    else:
        return
    if components not in (1, 3):
        return
    mode = "RGB" if components == 3 else "L"
    width, height = int(image["/Width"]), int(image["/Height"])
    original = len(image._data)
    if original < 10_000:
        return
    lossless = {"/FlateDecode", "/ASCII85Decode", "/ASCIIHexDecode", "/LZWDecode"}
    if filters and filters[-1] == "/DCTDecode" and set(filters[:-1]) <= lossless:
        picture = Image.open(io.BytesIO(image.get_data()))  # get_data leaves the JPEG layer encoded
        if picture.mode != mode:
            return
    elif set(filters) <= lossless:
        pixels = image.get_data()
        if len(pixels) != width * height * components:
            return
        picture = Image.frombytes(mode, (width, height), pixels)
    else:
        return
    scale = min(1.0, max_side / max(width, height))
    if scale < 1:
        picture = picture.resize((max(1, round(width * scale)), max(1, round(height * scale))), Image.LANCZOS)
    output = io.BytesIO()
    picture.save(output, "JPEG", quality=quality, optimize=True)
    encoded = output.getvalue()
    if len(encoded) >= original * 0.9:
        return
    image._data = encoded
    image.decoded_self = None
    image[NameObject("/Filter")] = NameObject("/DCTDecode")
    image[NameObject("/Width")] = NumberObject(picture.width)
    image[NameObject("/Height")] = NumberObject(picture.height)
    image.pop("/DecodeParms", None)


def compress_pdf(data, level="recommended"):
    """-> (pdf bytes, page count). Returns the input unchanged when nothing is gained."""
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import StreamObject

    if isinstance(level, str) and level not in COMPRESS_LEVELS:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    dpi, quality = COMPRESS_LEVELS[level] if isinstance(level, str) else level
    writer = PdfWriter(clone_from=PdfReader(io.BytesIO(data)))  # keeps bookmarks, forms and metadata
    seen = set()

    def visit(resources, max_side):
        xobjects = resources.get_object().get("/XObject") if resources is not None else None
        if xobjects is None:
            return
        for reference in xobjects.get_object().values():
            item = reference.get_object()
            if id(item) in seen or not isinstance(item, StreamObject):
                continue
            seen.add(id(item))
            if item.get("/Subtype") == "/Form":
                visit(item.get("/Resources"), max_side)
            elif item.get("/Subtype") == "/Image":
                try:
                    shrink_pdf_image(item, max_side, quality)
                except Exception:  # an unreadable picture is left as it was
                    pass

    for page in writer.pages:
        # A picture never needs more pixels than the page's long side at the target resolution.
        visit(page.get("/Resources"), round(max(float(page.mediabox.width), float(page.mediabox.height)) / 72 * dpi))
        page.compress_content_streams(level=9)
    writer.compress_identical_objects()
    output = io.BytesIO()
    writer.write(output)
    result = output.getvalue()
    return (result if len(result) < len(data) else data), len(writer.pages)


def size_label(size):
    return f"{size / 1048576:.1f} MB" if size >= 1048576 else f"{size / 1024:.1f} KB"


def parse_target(value):
    """A wanted maximum size in MB, as typed -> bytes; blank -> None."""
    text = str(value or "").strip().replace(",", ".")
    if not text:
        return None
    try:
        megabytes = float(text)
    except ValueError as error:
        raise RuntimeError("Enter the maximum size as a number of MB.") from error
    if not 0.02 <= megabytes <= 10_000:
        raise RuntimeError("Enter a maximum size from 0.02 to 10000 MB.")
    return int(megabytes * 1024 * 1024)


def compress_pdf_to(data, target):
    """Try stronger and stronger settings until the PDF fits -> (bytes, page count, note)."""
    best, pages = data, None
    for settings in ((200, 85), (144, 70), (96, 50), (72, 40), (50, 30)):
        out, pages = compress_pdf(data, settings)
        best = min(best, out, key=len)
        if len(best) <= target:
            return best, pages, size_change(len(data), len(best)) if len(best) < len(data) else "Already small enough"
    note = (f"Could not get under {size_label(target)}; the smallest possible is {size_label(len(best))}. "
            "Text and drawings cannot be shrunk like pictures")
    return best, pages, note


def size_change(before, after):
    label = size_label
    if after >= before:
        return f"Already compact ({label(before)}); the original file is returned"
    return f"{label(before)} to {label(after)}, {100 * (before - after) / before:.0f}% smaller"


def overlay_pdf(data, draw):
    from pypdf import PdfReader, PdfWriter
    from reportlab.pdfgen import canvas

    reader = PdfReader(io.BytesIO(data))
    writer = PdfWriter(clone_from=reader)
    for page in writer.pages:
        box = page.cropbox
        left, bottom, right, top = (float(v) for v in (box.left, box.bottom, box.right, box.top))
        rotation = page.rotation % 360
        width, height = right - left, top - bottom
        if rotation in (90, 270):
            width, height = height, width
        packet = io.BytesIO()
        overlay = canvas.Canvas(packet, pagesize=(width, height))
        draw(overlay, width, height)
        overlay.save()
        packet.seek(0)
        # Map the upright overlay onto the visible box, undoing the page's /Rotate.
        matrix = {
            90: (0, 1, -1, 0, right, bottom),
            180: (-1, 0, 0, -1, right, top),
            270: (0, -1, 1, 0, left, top),
        }.get(rotation, (1, 0, 0, 1, left, bottom))
        page.merge_transformed_page(PdfReader(packet).pages[0], matrix, over=True)
    if not writer.pages:
        raise RuntimeError("This PDF has no pages.")
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(writer.pages)


def watermark_pdf(data, text, opacity=0.15, size=40):
    from reportlab.lib import colors

    text = re.sub(r"\s+", " ", unquote(text or "")).strip()[:80]
    if not text:
        raise RuntimeError("Enter watermark text.")
    opacity = min(max(float(opacity), 0.05), 0.5)
    sizes = {"small": 24, "medium": 40, "large": 60}
    font_size = sizes.get(str(size), 40)
    _, _, faces = pdf_font_faces()
    font_name = max(faces, key=lambda name: sum(ord(char) in faces[name] for char in text)) if faces else "Helvetica-Bold"

    def draw(canvas, width, height):
        canvas.saveState()
        canvas.translate(width / 2, height / 2)
        canvas.rotate(35)
        canvas.setFont(font_name, font_size)
        canvas.setFillColor(colors.HexColor("#0b5d3b"))
        canvas.setFillAlpha(opacity)
        canvas.drawCentredString(0, 0, text)
        canvas.restoreState()

    return overlay_pdf(data, draw)


def number_pdf_pages(data, position="center", start=1):
    from reportlab.lib import colors
    from reportlab.lib.units import mm

    position = unquote(position or "center")
    if position not in ("left", "center", "right"):
        raise RuntimeError("Page number position must be left, center, or right.")
    start = int(start)
    if start < 1:
        raise RuntimeError("Starting page number must be at least 1.")
    normal_font, _, _ = pdf_font_faces()
    current = start

    def draw(canvas, width, height):
        nonlocal current
        canvas.saveState()
        canvas.setFont(normal_font, 10)
        canvas.setFillColor(colors.HexColor("#6e6e73"))
        label = str(current)
        current += 1
        if position == "left":
            canvas.drawString(18 * mm, 10 * mm, label)
        elif position == "right":
            canvas.drawRightString(width - 18 * mm, 10 * mm, label)
        else:
            canvas.drawCentredString(width / 2, 10 * mm, label)
        canvas.restoreState()

    return overlay_pdf(data, draw)


def delete_pdf_pages(data, spec):
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(io.BytesIO(data))
    deleted = set(parse_page_ranges(spec, len(reader.pages)))
    kept = [index for index in range(len(reader.pages)) if index not in deleted]
    if not kept:
        raise RuntimeError("Keep at least one page in the PDF.")
    writer = PdfWriter()
    for index in kept:
        writer.add_page(reader.pages[index])
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(kept)


def reorder_pdf_pages(data, spec):
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(io.BytesIO(data))
    raw = re.sub(r"\s+", "", unquote(spec or ""))
    if not re.fullmatch(r"\d+(?:,\d+)*", raw):
        raise RuntimeError("List every page once with commas, for example: 3,1,2.")
    order = [int(value) - 1 for value in raw.split(",")]
    if sorted(order) != list(range(len(reader.pages))):
        raise RuntimeError(f"List every page from 1 to {len(reader.pages)} exactly once.")
    writer = PdfWriter()
    for index in order:
        writer.add_page(reader.pages[index])
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(order)


def need_pdf(name):
    if not name.lower().endswith(".pdf"):
        raise RuntimeError("Please choose a PDF file for this conversion.")


def need_docx(name):
    if not name.lower().endswith(".docx"):
        raise RuntimeError("Please choose a Word .docx file.")


def need_xlsx(name):
    if not name.lower().endswith(".xlsx"):
        raise RuntimeError("Please choose an Excel .xlsx file.")


def need_extension(name, extensions, label):
    if not name.lower().endswith(tuple(extensions)):
        raise RuntimeError(f"Please choose a {label} file.")


def need_image(name):
    need_extension(name, IMG_EXT, "PNG, JPG, WEBP, BMP, TIFF, AVIF, or HEIC image")


# ----------------------------------------------------------------------------
# Video and audio (FFmpeg)
# ----------------------------------------------------------------------------
# Uploads are untrusted: FFmpeg may only open local files, and only these container
# formats, so playlist-style inputs cannot make it read other files or the network.
MEDIA_INPUT_FORMATS = ("mov,mp4,m4a,3gp,3g2,mj2,matroska,webm,avi,flv,mpeg,mpegts,mpegvideo,"
                       "ogg,wav,mp3,flac,aac,asf,gif,aiff,amr")
MEDIA_STALL_SECONDS = 600   # give up when FFmpeg stops advancing for this long
MEDIA_MIN_LIMIT_SECONDS = 3600  # total limit: this, or ten times the length of the clip if that is more
MEDIA_SLOTS = threading.BoundedSemaphore(2)  # encoding uses every core; queueing more only stalls all of them
VIDEO_MIMES = {"mp4": "video/mp4", "webm": "video/webm", "mov": "video/quicktime", "mkv": "video/x-matroska"}
AUDIO_MIMES = {"mp3": "audio/mpeg", "m4a": "audio/mp4", "wav": "audio/wav", "ogg": "audio/ogg", "flac": "audio/flac"}
AUDIO_CODECS = {"mp3": "libmp3lame", "m4a": "aac", "ogg": "libvorbis", "wav": "pcm_s16le", "flac": "flac"}
EVEN_SIZE = "scale=trunc(iw/2)*2:trunc(ih/2)*2"  # H.264 and VP9 4:2:0 need even dimensions


def ffmpeg_path():
    try:
        import imageio_ffmpeg

        return imageio_ffmpeg.get_ffmpeg_exe()
    except (ImportError, RuntimeError):
        found = shutil.which("ffmpeg")
        if found:
            return found
        raise RuntimeError("Video and audio support is missing. Install requirements.txt and restart.")


CURRENT = threading.local()  # .job is set on the thread that is running a background job


def media_size(data):
    return data.stat().st_size if isinstance(data, Path) else len(data)


def ffmpeg_command(*input_and_output):
    return [ffmpeg_path(), "-hide_banner", "-nostdin", "-y", "-protocol_whitelist", "file",
            "-format_whitelist", MEDIA_INPUT_FORMATS, *input_and_output]


def media_duration(source):
    """Length in seconds as the container reports it, or None."""
    done = subprocess.run(ffmpeg_command("-i", str(source)), capture_output=True, timeout=120,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    found = re.search(rb"Duration: (\d+):(\d\d):(\d\d(?:\.\d+)?)", done.stderr)
    return int(found[1]) * 3600 + int(found[2]) * 60 + float(found[3]) if found else None


def expected_seconds(source, input_arguments):
    """How much footage the output should contain, for the progress bar and the time limit."""
    options = dict(zip(input_arguments[::2], input_arguments[1::2]))
    total = media_duration(source)
    start, length = float(options.get("-ss", 0)), options.get("-t")
    if total is not None:
        total = max(total - start, 0)
    if length is not None:
        total = float(length) if total is None else min(total, float(length))
    return total or None


def encode(source, target, arguments, input_arguments, job=None, joined=None, seconds=None):
    """`joined` replaces the single input with several ready-made input arguments, `seconds` long in total."""
    if joined is None:
        seconds = expected_seconds(source, list(input_arguments))
        command = ffmpeg_command("-loglevel", "error", "-nostats", "-progress", "pipe:1", *input_arguments,
                                 "-i", str(source), *arguments, "-map_metadata", "-1", str(target))
    else:
        command = [ffmpeg_path(), "-hide_banner", "-nostdin", "-y", "-loglevel", "error", "-nostats",
                   "-progress", "pipe:1", *joined, *arguments, "-map_metadata", "-1", str(target)]
    limit = max(MEDIA_MIN_LIMIT_SECONDS, (seconds or 0) * 10)
    log = target.with_name("ffmpeg.log")
    with open(log, "wb") as errors:
        process = subprocess.Popen(command, stdout=subprocess.PIPE, stderr=errors,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    started = advanced = time.monotonic()
    gave_up = threading.Event()

    def watch():
        while process.poll() is None:
            now = time.monotonic()
            if job is not None and job["cancelled"].is_set():
                process.kill()
            elif now - advanced > MEDIA_STALL_SECONDS or now - started > limit:
                gave_up.set()
                process.kill()
            time.sleep(0.5)

    watcher = threading.Thread(target=watch, daemon=True)
    watcher.start()
    last_position = None
    for line in process.stdout:
        key, _, value = line.decode("ascii", "replace").strip().partition("=")
        if key not in ("out_time_us", "frame") or value in ("N/A", ""):
            continue
        if (key, value) != last_position:
            last_position, advanced = (key, value), time.monotonic()
        if key == "out_time_us" and job is not None and seconds and value.isdigit():
            job["progress"] = min(int(value) / 1e6 / seconds, 0.99)
    process.wait()
    process.stdout.close()
    watcher.join()
    message = log.read_text("utf-8", "replace")
    log.unlink(missing_ok=True)
    if job is not None and job["cancelled"].is_set():
        raise RuntimeError("Cancelled.")
    if gave_up.is_set():
        raise RuntimeError("This file took too long to convert. Try a shorter clip.")
    if process.returncode != 0:
        if "matches no streams" in message or "does not contain any stream" in message:
            raise RuntimeError("This file has no track of the kind this tool needs.")
        if "No space left" in message:
            raise RuntimeError("The server ran out of disk space.")
        raise RuntimeError("This file could not be read as audio or video, or is damaged.")
    if "%" in target.name:  # a numbered series of pictures; the caller checks what appeared
        return
    if not target.is_file() or not target.stat().st_size:
        raise RuntimeError("Nothing was produced. Check the start and end times.")


def run_ffmpeg(data, output_extension, arguments, input_arguments=()):
    """`data` is the upload: bytes (returns bytes) or a file in a job folder (returns the output file)."""
    if not media_size(data):
        raise RuntimeError("This file is empty.")
    if isinstance(data, Path):  # a background job, which already holds an encoding slot
        target = data.with_name(f"output.{output_extension}")
        encode(data, target, arguments, input_arguments, getattr(CURRENT, "job", None))
        return target
    if not MEDIA_SLOTS.acquire(blocking=False):
        raise RuntimeError("Two media conversions are already running. Try again in a moment.")
    try:
        with tempfile.TemporaryDirectory(prefix="media_") as folder:
            source = Path(folder, "input")
            source.write_bytes(data)
            target = Path(folder, f"output.{output_extension}")
            encode(source, target, arguments, input_arguments)
            return target.read_bytes()
    finally:
        MEDIA_SLOTS.release()


def parse_time(value, label):
    """'90', '1:30' or '00:01:30.5' -> seconds; blank -> None."""
    text = (value or "").strip()
    if not text:
        return None
    if not re.fullmatch(r"(?:\d{1,2}:){0,2}\d{1,6}(?:\.\d{1,3})?", text):
        raise RuntimeError(f"{label} must be seconds or mm:ss, such as 90 or 1:30.")
    seconds = 0.0
    for part in text.split(":"):
        seconds = seconds * 60 + float(part)
    return seconds


def trim_window(start, end):
    """-> FFmpeg input arguments that keep start..end."""
    start, end = parse_time(start, "Start") or 0.0, parse_time(end, "End")
    if end is not None and end <= start:
        raise RuntimeError("End must be later than start.")
    window = ["-ss", f"{start:.3f}"]
    if end is not None:
        window += ["-t", f"{end - start:.3f}"]
    return window


def video_arguments(extension, crf=None, max_side=None, audio_rate="160k"):
    filters = [EVEN_SIZE]
    if max_side:
        filters.insert(0, f"scale='min({max_side},iw)':'min({max_side},ih)':force_original_aspect_ratio=decrease")
    arguments = ["-map", "0:V:0", "-map", "0:a:0?", "-vf", ",".join(filters), "-pix_fmt", "yuv420p"]
    if extension == "webm":
        return arguments + ["-c:v", "libvpx-vp9", "-crf", str(crf or 33), "-b:v", "0", "-deadline", "good",
                            "-cpu-used", "4", "-row-mt", "1", "-c:a", "libopus", "-b:a", "128k"]
    arguments += ["-c:v", "libx264", "-preset", "veryfast", "-crf", str(crf or 23), "-c:a", "aac", "-b:a", audio_rate]
    return arguments + (["-movflags", "+faststart"] if extension in ("mp4", "mov") else [])


def convert_video(data, filename, extension="mp4"):
    if extension not in VIDEO_MIMES:
        raise RuntimeError("Choose MP4, WebM, MOV, or MKV output.")
    out = run_ffmpeg(data, extension, video_arguments(extension))
    return out, VIDEO_MIMES[extension], f"{output_stem(filename)}.{extension}", f"Video converted to {extension.upper()}"


def compress_video_to(data, filename, target):
    """Re-encode so the MP4 is no bigger than `target` bytes."""
    before = media_size(data)
    if before <= target and filename.lower().endswith(".mp4"):
        return data, "video/mp4", safe_filename(filename), f"Already under {size_label(target)}; nothing was changed"
    with media_workspace(data) as (source, folder):
        seconds = media_duration(source)
        if not seconds:
            raise RuntimeError("The length of this video could not be read, so a size cannot be aimed for.")
        total = target * 8 * 0.94 / seconds  # bits per second, leaving room for the container
        sound = 128_000 if total > 1_200_000 else 96_000 if total > 500_000 else 48_000
        picture = total - sound
        if picture < 60_000:
            needed = (60_000 + 48_000) * seconds / 8 / 0.94
            raise RuntimeError(f"A video this long needs at least about {size_label(needed)}. Choose a bigger size.")
        out_file = folder / "output.mp4"
        for _attempt in range(3):
            side = 1920 if picture > 2_500_000 else 1280 if picture > 1_000_000 else 854 if picture > 350_000 else 640
            arguments = video_arguments("mp4", max_side=side, audio_rate=str(sound))
            position = arguments.index("-crf")
            arguments[position:position + 2] = ["-b:v", str(int(picture)), "-maxrate", str(int(picture * 1.3)),
                                                "-bufsize", str(int(picture * 2))]
            encode(source, out_file, arguments, [], getattr(CURRENT, "job", None))
            size = out_file.stat().st_size
            if size <= target:
                break
            picture = max(30_000, picture * target / size * 0.92)
        else:
            raise RuntimeError(f"Could not get this video under {size_label(target)}. Choose a bigger size.")
        out = out_file if isinstance(data, Path) else out_file.read_bytes()
    return out, "video/mp4", f"{output_stem(filename)}_compressed.mp4", size_change(before, size)


def compress_audio(data, filename, level="recommended"):
    levels = {"light": ("160k", "4", []), "recommended": ("96k", "2", []), "strong": ("64k", "0", ["-ac", "1"])}
    if level not in levels:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    rate, quality, channels = levels[level]
    kind = filename.lower().rsplit(".", 1)[-1]
    extension = kind if kind in ("m4a", "ogg") else "mp3"
    amount = ["-q:a", quality] if extension == "ogg" else ["-b:a", rate]
    out = run_ffmpeg(data, extension, ["-map", "0:a:0", "-vn", "-c:a", AUDIO_CODECS[extension], *amount, *channels])
    before, after = media_size(data), media_size(out)
    if after >= before and kind == extension:
        return data, AUDIO_MIMES[extension], safe_filename(filename), size_change(before, after)
    note = size_change(before, after) if after < before else f"Saved as {extension.upper()}, but not smaller"
    return out, AUDIO_MIMES[extension], f"{output_stem(filename)}_compressed.{extension}", note


def compress_gif(data, filename, level="recommended"):
    levels = {"light": (900, 15, 256), "recommended": (640, 12, 128), "strong": (420, 8, 64)}
    if level not in levels:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    if not filename.lower().endswith(".gif"):
        raise RuntimeError("Choose a GIF.")
    width, rate, colors = levels[level]
    # Dropping frames by time (not resampling) keeps the playing speed of slow and fast GIFs alike.
    graph = (f"select='isnan(prev_selected_t)+gte(t-prev_selected_t,{1 / rate - 0.001:.4f})',"
             f"scale='min({width},iw)':-1:flags=lanczos,split[a][b];[a]palettegen=max_colors={colors}[p];"
             "[b][p]paletteuse=dither=bayer:bayer_scale=3")
    out = run_ffmpeg(data, "gif", ["-map", "0:v:0", "-vf", graph, "-fps_mode", "vfr", "-loop", "0"])
    before, after = media_size(data), media_size(out)
    if after >= before:
        return data, "image/gif", safe_filename(filename), size_change(before, after)
    return out, "image/gif", f"{output_stem(filename)}_compressed.gif", size_change(before, after)


def compress_video(data, filename, level="recommended", target=""):
    limit = parse_target(target)
    if limit:
        return compress_video_to(data, filename, limit)
    levels = {"light": (26, 3840, "160k"), "recommended": (29, 1920, "128k"), "strong": (33, 1280, "96k")}
    if level not in levels:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    out = run_ffmpeg(data, "mp4", video_arguments("mp4", *levels[level]))
    before, after = media_size(data), media_size(out)
    if after >= before and filename.lower().endswith(".mp4"):
        return data, "video/mp4", safe_filename(filename), size_change(before, after)
    note = size_change(before, after) if after < before else "Converted to MP4, but not smaller than the original"
    return out, "video/mp4", f"{output_stem(filename)}_compressed.mp4", note


def video_to_gif(data, filename, start="", length="5", width="480", fps="10"):
    begin = parse_time(start, "Start") or 0.0
    seconds = parse_time(length, "Length") or 5.0
    if not 0 < seconds <= 60:
        raise RuntimeError("A GIF can be up to 60 seconds long.")
    width, fps = min(max(int(width), 80), 1280), min(max(int(fps), 1), 30)
    graph = (f"fps={fps},scale='min({width},iw)':-2:flags=lanczos,"
             "split[a][b];[a]palettegen[p];[b][p]paletteuse")
    out = run_ffmpeg(data, "gif", ["-map", "0:V:0", "-vf", graph, "-loop", "0"],
                     ["-ss", f"{begin:.3f}", "-t", f"{seconds:.3f}"])
    return out, "image/gif", f"{output_stem(filename)}.gif", f"{seconds:g} second GIF at {fps} frames per second"


def trim_video(data, filename, start="", end=""):
    out = run_ffmpeg(data, "mp4", video_arguments("mp4", crf=20), trim_window(start, end))
    return out, "video/mp4", f"{output_stem(filename)}_trimmed.mp4", "Trimmed and re-encoded to MP4"


def mute_video(data, filename):
    extension = filename.lower().rsplit(".", 1)[-1]
    if extension not in VIDEO_MIMES:
        extension = "mkv"  # takes any video stream without re-encoding
    out = run_ffmpeg(data, extension, ["-map", "0:V:0", "-c", "copy", "-an"])
    return out, VIDEO_MIMES[extension], f"{output_stem(filename)}_muted.{extension}", "Sound removed; picture unchanged"


def audio_arguments(extension, bitrate="192"):
    arguments = ["-map", "0:a:0", "-vn", "-c:a", AUDIO_CODECS[extension]]
    if extension == "wav":
        arguments += ["-rf64", "auto"]
    if extension in ("mp3", "m4a", "ogg"):
        if str(bitrate) not in ("96", "128", "192", "256", "320"):
            raise RuntimeError("Choose a bitrate of 96, 128, 192, 256, or 320 kbps.")
        if extension == "ogg":
            # Vorbis refuses a fixed bitrate that is too high for mono or low sample rates; a quality level always fits.
            arguments += ["-q:a", {"96": "2", "128": "4", "192": "6", "256": "8", "320": "9"}[str(bitrate)]]
        else:
            arguments += ["-b:a", f"{bitrate}k"]
    return arguments


def convert_audio(data, filename, extension="mp3", bitrate="192"):
    if extension not in AUDIO_MIMES:
        raise RuntimeError("Choose MP3, M4A, WAV, OGG, or FLAC output.")
    out = run_ffmpeg(data, extension, audio_arguments(extension, bitrate))
    return out, AUDIO_MIMES[extension], f"{output_stem(filename)}.{extension}", f"Audio saved as {extension.upper()}"


def trim_audio(data, filename, start="", end=""):
    extension = filename.lower().rsplit(".", 1)[-1]
    if extension not in AUDIO_MIMES:
        extension = "mp3"
    out = run_ffmpeg(data, extension, audio_arguments(extension), trim_window(start, end))
    return out, AUDIO_MIMES[extension], f"{output_stem(filename)}_trimmed.{extension}", f"Trimmed to {extension.upper()}"


TURNS = {"90": "transpose=1", "180": "hflip,vflip", "270": "transpose=2", "flip-h": "hflip", "flip-v": "vflip"}


def rotate_video(data, filename, turn="90"):
    if turn not in TURNS:
        raise RuntimeError("Choose how to turn the video.")
    arguments = video_arguments("mp4", crf=20)
    position = arguments.index("-vf") + 1
    arguments[position] = f"{TURNS[turn]},{arguments[position]}"
    out = run_ffmpeg(data, "mp4", arguments)
    return out, "video/mp4", f"{output_stem(filename)}_rotated.mp4", "Turned and saved as MP4"


def change_speed(data, filename, speed="2"):
    tempos = {"0.5": "atempo=0.5", "0.75": "atempo=0.75", "1.25": "atempo=1.25", "1.5": "atempo=1.5",
              "2": "atempo=2.0", "4": "atempo=2.0,atempo=2.0"}
    if speed not in tempos:
        raise RuntimeError("Choose one of the speeds.")
    arguments = video_arguments("mp4", crf=22)
    position = arguments.index("-vf") + 1
    arguments[position] = f"setpts=PTS/{speed},{arguments[position]}"
    out = run_ffmpeg(data, "mp4", arguments + ["-af", tempos[speed]])
    return out, "video/mp4", f"{output_stem(filename)}_{speed}x.mp4", f"Plays at {speed}× speed"


def change_volume(data, filename, change="loudness"):
    filters = {"loudness": "loudnorm=I=-16:TP=-1.5:LRA=11", "-10": "volume=-10dB", "-5": "volume=-5dB",
               "5": "volume=5dB", "10": "volume=10dB"}
    if change not in filters:
        raise RuntimeError("Choose how to change the volume.")
    extension = filename.lower().rsplit(".", 1)[-1]
    if extension not in AUDIO_MIMES:
        extension = "mp3"
    arguments = audio_arguments(extension) + ["-af", filters[change]]
    if change == "loudness":
        arguments += ["-ar", "48000"]  # the loudness filter would otherwise hand on 192 kHz
    out = run_ffmpeg(data, extension, arguments)
    note = "Loudness evened out" if change == "loudness" else f"Volume changed by {int(change):+d} dB"
    return out, AUDIO_MIMES[extension], f"{output_stem(filename)}_volume.{extension}", note


@contextlib.contextmanager
def media_workspace(data):
    """-> (upload as a file, folder to work in). In a job that is the job's folder; otherwise a temporary one."""
    if not media_size(data):
        raise RuntimeError("This file is empty.")
    if isinstance(data, Path):
        yield data, data.parent
        return
    if not MEDIA_SLOTS.acquire(blocking=False):
        raise RuntimeError("Two media conversions are already running. Try again in a moment.")
    try:
        with tempfile.TemporaryDirectory(prefix="media_") as folder:
            source = Path(folder, "input")
            source.write_bytes(data)
            yield source, Path(folder)
    finally:
        MEDIA_SLOTS.release()


def video_frames(data, filename, every="5"):
    if every not in ("1", "5", "10", "30", "60"):
        raise RuntimeError("Choose how often to save a picture.")
    stem = output_stem(filename)
    with media_workspace(data) as (source, folder):
        frames = folder / "frames"
        frames.mkdir()
        encode(source, frames / "frame-%04d.jpg",
               ["-map", "0:V:0", "-vf", f"fps=1/{every}", "-frames:v", "600", "-q:v", "3"], [],
               getattr(CURRENT, "job", None))
        pictures = sorted(frames.glob("frame-*.jpg"))
        if not pictures:
            raise RuntimeError("No pictures could be taken. The video may be shorter than the gap chosen.")
        target = folder / "output.zip"
        with zipfile.ZipFile(target, "w", zipfile.ZIP_STORED) as archive:
            for picture in pictures:
                archive.write(picture, f"{stem}_{picture.name}")
        shutil.rmtree(frames, ignore_errors=True)
        out = target if isinstance(data, Path) else target.read_bytes()
    return out, "application/zip", f"{stem}_frames.zip", f"{len(pictures)} pictures, one every {every} s (up to 600)"


def joined_inputs(source, sizes):
    """The upload is several files one after another -> FFmpeg input arguments and probe result for each."""
    parts = [part for part in str(sizes).split(",") if part]
    if not all(part.isdigit() and int(part) > 0 for part in parts) or not 2 <= len(parts) <= 20:
        raise RuntimeError("Choose from 2 to 20 files to join.")
    if sum(map(int, parts)) != source.stat().st_size:
        raise RuntimeError("The files did not arrive completely. Try again.")
    inputs, offset = [], 0
    for number, size in enumerate(map(int, parts), 1):
        # "subfile" reads one slice of the upload, so joining needs no second copy on disk.
        arguments = ["-protocol_whitelist", "file,subfile", "-format_whitelist", MEDIA_INPUT_FORMATS,
                     "-i", f"subfile,,start,{offset},end,{offset + size},,:{source}"]
        offset += size
        done = subprocess.run([ffmpeg_path(), "-hide_banner", "-nostdin", *arguments], capture_output=True,
                              timeout=120, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        report = done.stderr.decode("utf-8", "replace")
        length = re.search(r"Duration: (\d+):(\d\d):(\d\d(?:\.\d+)?)", report)
        picture = re.search(r"Stream #.*?: Video: (?!mjpeg|png).*?, (\d{2,5})x(\d{2,5})", report)
        if "Input #0" not in report:
            raise RuntimeError(f"File {number} could not be read as audio or video, or is damaged.")
        size_seen = (int(picture[1]), int(picture[2])) if picture else None
        if size_seen and re.search(r"rotation of -?(90|270)\.", report):
            size_seen = size_seen[::-1]  # phone videos are often stored sideways
        inputs.append({
            "arguments": arguments, "number": number, "size": size_seen, "audio": ": Audio: " in report,
            "seconds": int(length[1]) * 3600 + int(length[2]) * 60 + float(length[3]) if length else None,
        })
    return inputs


def join_videos(data, filename, sizes=""):
    with media_workspace(data) as (source, folder):
        inputs = joined_inputs(source, sizes)
        for item in inputs:
            if not item["size"] or not item["seconds"]:
                raise RuntimeError(f"File {item['number']} is not a video that can be joined.")
        # Every clip is fitted into the first one's frame, adding black bars where the shape differs.
        width, height = (max(2, value // 2 * 2) for value in inputs[0]["size"])
        chains, labels = [], ""
        for index, item in enumerate(inputs):
            chains.append(f"[{index}:V:0]scale={width}:{height}:force_original_aspect_ratio=decrease,"
                          f"pad={width}:{height}:(ow-iw)/2:(oh-ih)/2,setsar=1,fps=30,format=yuv420p[v{index}]")
            sound = (f"[{index}:a:0]aresample=48000,aformat=channel_layouts=stereo,"
                     f"apad,atrim=duration={item['seconds']:.3f}" if item["audio"]
                     else f"anullsrc=r=48000:cl=stereo,atrim=duration={item['seconds']:.3f}")
            chains.append(f"{sound}[a{index}]")
            labels += f"[v{index}][a{index}]"
        graph = ";".join(chains) + f";{labels}concat=n={len(inputs)}:v=1:a=1[v][a]"
        target = folder / "output.mp4"
        encode(source, target, ["-filter_complex", graph, "-map", "[v]", "-map", "[a]", "-c:v", "libx264",
                                "-preset", "veryfast", "-crf", "22", "-c:a", "aac", "-b:a", "160k",
                                "-movflags", "+faststart"], [], getattr(CURRENT, "job", None),
               joined=[argument for item in inputs for argument in item["arguments"]],
               seconds=sum(item["seconds"] for item in inputs))
        out = target if isinstance(data, Path) else target.read_bytes()
    return out, "video/mp4", f"{output_stem(filename)}_joined.mp4", f"{len(inputs)} videos joined into one MP4"


def join_audio(data, filename, sizes="", extension="mp3"):
    if extension not in AUDIO_MIMES:
        raise RuntimeError("Choose MP3, M4A, WAV, OGG, or FLAC output.")
    with media_workspace(data) as (source, folder):
        inputs = joined_inputs(source, sizes)
        for item in inputs:
            if not item["audio"]:
                raise RuntimeError(f"File {item['number']} has no sound.")
        graph = ";".join(f"[{index}:a:0]aresample=48000,aformat=channel_layouts=stereo[a{index}]"
                         for index in range(len(inputs)))
        graph += ";" + "".join(f"[a{index}]" for index in range(len(inputs)))
        graph += f"concat=n={len(inputs)}:v=0:a=1[a]"
        arguments = audio_arguments(extension)
        arguments[arguments.index("0:a:0")] = "[a]"
        target = folder / f"output.{extension}"
        encode(source, target, ["-filter_complex", graph, *arguments], [], getattr(CURRENT, "job", None),
               joined=[argument for item in inputs for argument in item["arguments"]],
               seconds=sum(item["seconds"] or 0 for item in inputs))
        out = target if isinstance(data, Path) else target.read_bytes()
    return (out, AUDIO_MIMES[extension], f"{output_stem(filename)}_joined.{extension}",
            f"{len(inputs)} recordings joined")


# ----------------------------------------------------------------------------
# Background jobs for video and audio
# ----------------------------------------------------------------------------
# A job's id is an unguessable token: only the browser that started it can see or fetch it.
# The upload is deleted as soon as it is converted. The result is kept for two days (it survives
# restarts, described by job.json beside it) and then deleted, or earlier if its owner deletes it.
JOBS = {}
JOBS_LOCK = threading.Lock()
JOB_ROOT = Path(tempfile.gettempdir(), "qilvestoir_jobs")
MAX_ACTIVE_JOBS = 6
JOB_KEEP_SECONDS = 2 * 24 * 3600  # how long a finished result is kept
JOB_ERROR_SECONDS = 3600          # how long a failure is remembered
# Ceiling for kept results plus uploads in flight, so two days of large files cannot fill the disk.
MAX_STORED_BYTES = int(os.environ.get("QILVESTOIR_STORAGE_GB", "50")) * 1024 ** 3
RESULT_FIELDS = ("filename", "mime", "method", "size", "finished")
JOB_ABANDONED_SECONDS = 300  # an unfinished job nobody asks about any more is cancelled
ACTIVE_STATES = ("uploading", "queued", "running")
_job_cleaner = None


def save_job(job):
    record = {key: job[key] for key in RESULT_FIELDS}
    record["output"] = job["output"].name
    partial = job["folder"] / "job.json.part"
    partial.write_text(json.dumps(record), "utf-8")
    partial.replace(job["folder"] / "job.json")


def load_jobs():
    """Bring back results kept by an earlier run; delete expired and half-finished ones."""
    if not JOB_ROOT.is_dir():
        return
    for folder in JOB_ROOT.iterdir():
        try:
            record = json.loads((folder / "job.json").read_text("utf-8"))
            output = folder / Path(record["output"]).name
            if time.time() - record["finished"] > JOB_KEEP_SECONDS or not output.is_file():
                raise ValueError("expired")
            job = {key: record[key] for key in RESULT_FIELDS}
        except (OSError, ValueError, KeyError, TypeError):
            shutil.rmtree(folder, ignore_errors=True)
            continue
        job.update(folder=folder, output=output, state="done", progress=1.0, seen=time.time(),
                   upload_bytes=0, cancelled=threading.Event())
        with JOBS_LOCK:
            JOBS[folder.name] = job


def remove_job(job_id):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
    if job is None:
        return
    # delete the files first, so nobody who sees the job gone finds its folder still there
    shutil.rmtree(job["folder"], ignore_errors=True)
    with JOBS_LOCK:
        if JOBS.get(job_id) is job:
            JOBS.pop(job_id, None)


def cancel_job(job_id):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
    if job is None:
        return
    job["cancelled"].set()
    if job["state"] not in ACTIVE_STATES:  # a running job removes itself once FFmpeg has stopped
        remove_job(job_id)


def cancel_active_jobs():
    """Stop work in progress (on shutdown); finished results stay for their two days."""
    for job_id, job in list(JOBS.items()):
        if job["state"] in ACTIVE_STATES:
            cancel_job(job_id)
            shutil.rmtree(job["folder"], ignore_errors=True)


def clean_jobs(now=None):
    now = time.time() if now is None else now
    keep = {"done": JOB_KEEP_SECONDS, "error": JOB_ERROR_SECONDS}
    for job_id, job in list(JOBS.items()):
        if job["state"] in ("queued", "running") and now - job["seen"] > JOB_ABANDONED_SECONDS:
            cancel_job(job_id)
        elif job["state"] in keep and now - job["finished"] > keep[job["state"]]:
            remove_job(job_id)


def start_job_cleaner():
    global _job_cleaner

    def loop():
        while True:
            time.sleep(30)
            clean_jobs()

    if _job_cleaner is None:
        _job_cleaner = threading.Thread(target=loop, daemon=True)
        _job_cleaner.start()


def create_job(size):
    """Reserve a folder for an upload of `size` bytes."""
    if size <= 0:
        raise RequestError("This file is empty.")
    if size > MAX_MEDIA_BYTES:
        raise RequestError(f"Video and audio uploads are limited to {gb_label(MAX_MEDIA_BYTES)}.", 413)
    JOB_ROOT.mkdir(parents=True, exist_ok=True)
    start_job_cleaner()
    with JOBS_LOCK:
        pending = sum(job["upload_bytes"] for job in JOBS.values() if job["state"] in ACTIVE_STATES)
        stored = sum(job.get("size", 0) for job in JOBS.values() if job["state"] == "done")
        if stored + (pending + size) * 2 > MAX_STORED_BYTES:
            raise RequestError("Result storage is full. Delete an old result, or wait for one to expire.", 507)
        if shutil.disk_usage(JOB_ROOT).free < (pending + size) * 2 + 500 * 1024 * 1024:
            raise RequestError("The server does not have enough free disk space for this file.", 507)
        if sum(job["state"] in ACTIVE_STATES for job in JOBS.values()) >= MAX_ACTIVE_JOBS:
            raise RequestError("Too many media conversions are waiting. Try again later.", 503)
        job_id = secrets.token_urlsafe(18)
        folder = JOB_ROOT / job_id
        folder.mkdir()
        JOBS[job_id] = {"folder": folder, "state": "uploading", "progress": None, "seen": time.time(), "upload_bytes": size,
                        "cancelled": threading.Event()}
    return job_id, folder / "input"


def run_job(job_id, function, filename, arguments):
    job = JOBS[job_id]
    source = job["folder"] / "input"
    holding = False
    try:
        while not job["cancelled"].is_set() and not holding:
            holding = MEDIA_SLOTS.acquire(timeout=0.5)
        if not holding:
            return
        job["state"] = "running"
        CURRENT.job = job
        out, mime, name, method = function(source, filename, **arguments)
        if out != source:
            source.unlink(missing_ok=True)
        job.update(output=out, mime=mime, filename=safe_filename(name), method=method,
                   size=out.stat().st_size, progress=1.0, finished=time.time())
        save_job(job)
        job["state"] = "done"
    except Exception as error:
        source.unlink(missing_ok=True)
        job.update(error=friendly_error(error), finished=time.time(), state="error")
    finally:
        CURRENT.job = None
        if holding:
            MEDIA_SLOTS.release()
        if job["cancelled"].is_set():
            remove_job(job_id)


def job_status(job_id):
    job = JOBS.get(job_id)
    if job is None or job["cancelled"].is_set():
        raise RequestError("This conversion is no longer available. Run it again.", 404)
    job["seen"] = time.time()
    keys = ("state", "progress", "error", "filename", "method", "size", "mime")
    status = {key: job[key] for key in keys if key in job}
    if job["state"] == "done":
        status["expires_in"] = max(0, round(job["finished"] + JOB_KEEP_SECONDS - time.time()))
    return status


# ----------------------------------------------------------------------------
# Image editing: resize, compress, remove metadata
# ----------------------------------------------------------------------------
IMAGE_SAVE_TYPES = {"JPEG": ("jpg", "image/jpeg"), "PNG": ("png", "image/png"), "WEBP": ("webp", "image/webp"),
                    "BMP": ("bmp", "image/bmp"), "TIFF": ("tiff", "image/tiff"), "AVIF": ("avif", "image/avif")}


def edit_images(files, change, quality):
    """Apply `change(image) -> (image, save options)` to every page, keeping each file's format.

    Saved files carry no metadata. HEIC and other input-only formats become JPEG.
    -> [(filename, extension, mime, bytes, kept the format)]
    """
    from PIL import Image, ImageOps

    results = []
    for filename, data in files:
        need_image(filename)
        try:
            with Image.open(io.BytesIO(data)) as source:
                kind = "JPEG" if source.format == "MPO" else source.format
                if getattr(source, "is_animated", False) and kind not in ("TIFF", "JPEG"):
                    raise RuntimeError(f"'{safe_filename(filename)}' is animated; that is not supported here.")
                same_format = kind in IMAGE_SAVE_TYPES
                if not same_format:
                    kind = "JPEG"
                pages, options = [], {}
                for frame in image_pages(source):
                    image = ImageOps.exif_transpose(frame).copy()
                    keep = {key: image.info[key] for key in ("icc_profile", "transparency", "dpi") if key in image.info}
                    image.info = {}
                    image.info.update({key: value for key, value in keep.items() if key == "transparency"})
                    image, options = change(image, kind)
                    if kind == "JPEG" and image.mode not in ("RGB", "L", "CMYK"):
                        rgba = image.convert("RGBA")
                        image = Image.new("RGB", rgba.size, "white")
                        image.paste(rgba, mask=rgba.getchannel("A"))
                    options.update({key: value for key, value in keep.items() if key != "transparency"})
                    pages.append(image)
        except RuntimeError:
            raise
        except Exception as error:
            raise RuntimeError(f"Could not read '{safe_filename(filename)}' as an image.") from error
        if kind in ("JPEG", "WEBP", "AVIF"):
            options.setdefault("quality", quality)
        if kind in ("JPEG", "PNG"):
            options.setdefault("optimize", True)
        if kind == "TIFF":
            options.setdefault("compression", "tiff_adobe_deflate")
            if len(pages) > 1:
                options.update(save_all=True, append_images=pages[1:])
        output = io.BytesIO()
        pages[0].save(output, kind, **options)
        extension, mime = IMAGE_SAVE_TYPES[kind]
        results.append((filename, extension, mime, output.getvalue(), same_format))
    return results


def bundle_images(results, suffix):
    """-> (bytes, mime, filename): the one result itself, or a ZIP of all of them."""
    if len(results) == 1:
        filename, extension, mime, data, _ = results[0]
        return data, mime, f"{output_stem(filename)}_{suffix}.{extension}"
    stems = Counter(output_stem(item[0]) for item in results)
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for index, (filename, extension, _, data, _) in enumerate(results, 1):
            stem = output_stem(filename)
            archive.writestr(f"{stem}_{index}.{extension}" if stems[stem] > 1 else f"{stem}.{extension}", data)
    return output.getvalue(), "application/zip", f"images_{suffix}.zip"


def resize_images(files, width="", height=""):
    from PIL import Image

    def size(value):
        text = str(value or "").strip()
        if not text:
            return None
        if not text.isdigit() or not 1 <= int(text) <= 20000:
            raise RuntimeError("Width and height must be whole numbers from 1 to 20000.")
        return int(text)

    width, height = size(width), size(height)
    if not width and not height:
        raise RuntimeError("Enter a maximum width, a maximum height, or both.")

    def change(image, _kind):
        if image.mode in ("1", "P"):
            image = image.convert("RGBA")
        image.thumbnail((width or 100000, height or 100000), Image.LANCZOS)  # keeps shape, never enlarges
        return image, {}

    out, mime, name = bundle_images(edit_images(files, change, 90), "resized")
    return out, mime, name, "Resized to fit, keeping the shape; smaller pictures are not enlarged"


def fit_picture(filename, data, target):
    """-> (name, extension, mime, bytes no bigger than `target`, kept the format)."""
    from PIL import Image, ImageOps

    need_image(filename)
    try:
        with Image.open(io.BytesIO(data)) as source:
            kind = "JPEG" if source.format == "MPO" else source.format
            if getattr(source, "n_frames", 1) > 1 and source.format != "MPO":
                raise RuntimeError(f"'{safe_filename(filename)}' has several frames or pages; that is not supported here.")
            image = ImageOps.exif_transpose(source).copy()
    except RuntimeError:
        raise
    except Exception as error:
        raise RuntimeError(f"Could not read '{safe_filename(filename)}' as an image.") from error
    same = kind in ("JPEG", "PNG", "WEBP", "AVIF")
    if not same:
        kind = "JPEG"
    extension, mime = IMAGE_SAVE_TYPES[kind]
    if same and len(data) <= target:
        return filename, extension, mime, data, True
    if kind == "JPEG" and image.mode not in ("RGB", "L"):
        rgba = image.convert("RGBA")
        image = Image.new("RGB", rgba.size, "white")
        image.paste(rgba, mask=rgba.getchannel("A"))
    elif image.mode in ("1", "P", "CMYK"):
        image = image.convert("RGBA")
    picture = image
    while True:
        for step in ((None, 256, 96) if kind == "PNG" else (85, 72, 60, 48, 36)):
            output = io.BytesIO()
            if kind == "PNG":
                reduced = picture
                if step and picture.mode in ("RGB", "RGBA"):
                    method = Image.Quantize.FASTOCTREE if picture.mode == "RGBA" else Image.Quantize.MEDIANCUT
                    reduced = picture.quantize(step, method=method)
                reduced.save(output, "PNG", optimize=True)
            else:
                picture.save(output, kind, quality=step)
            if output.tell() <= target:
                return filename, extension, mime, output.getvalue(), same
        if max(picture.size) <= 32:
            raise RuntimeError(f"'{safe_filename(filename)}' cannot be made that small.")
        # Still too big: fewer pixels, then try the qualities again.
        picture = image.resize((max(1, picture.width * 4 // 5), max(1, picture.height * 4 // 5)), Image.LANCZOS)


def compress_images(files, level="recommended", target=""):
    from PIL import Image

    limit = parse_target(target)
    if limit:
        results = [fit_picture(filename, data, limit) for filename, data in files]
        out, mime, name = bundle_images(results, "compressed")
        note = size_change(sum(len(data) for _, data in files), sum(len(item[3]) for item in results))
        return out, mime, name, f"Each under {size_label(limit)}. {note}"
    levels = {"light": (85, None), "recommended": (70, 256), "strong": (50, 128)}
    if level not in levels:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    quality, colors = levels[level]

    def change(image, kind):
        if kind == "PNG" and colors and image.mode in ("RGB", "RGBA"):
            method = Image.Quantize.FASTOCTREE if image.mode == "RGBA" else Image.Quantize.MEDIANCUT
            image = image.quantize(colors, method=method)
        return image, {"progressive": True} if kind == "JPEG" else {}

    results = edit_images(files, change, quality)
    # Never hand back something bigger than what came in.
    results = [(name, extension, mime, original if same and len(data) >= len(original) else data, same)
               for (name, extension, mime, data, same), (_, original) in zip(results, files)]
    out, mime, name = bundle_images(results, "compressed")
    note = size_change(sum(len(data) for _, data in files), sum(len(item[3]) for item in results))
    return out, mime, name, note


MAX_UNPACKED_BYTES = 600 * 1024 * 1024  # what an uploaded archive or Office file may expand to
MAX_ARCHIVE_ENTRIES = 5000


def compress_office(files, level="recommended"):
    """Shrink the pictures inside a .docx, .pptx or .xlsx; everything else is kept as it is."""
    from PIL import Image

    levels = {"light": (2200, 85), "recommended": (1600, 72), "strong": (1100, 55)}
    if level not in levels:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    side, quality = levels[level]
    filename, data = only_file(files, (".docx", ".pptx", ".xlsx"), "Word, PowerPoint, or Excel (.docx, .pptx, .xlsx)")
    try:
        source = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as error:
        raise RuntimeError("This file is damaged, password protected, or not really that type.") from error
    entries = source.infolist()
    if len(entries) > MAX_ARCHIVE_ENTRIES or sum(entry.file_size for entry in entries) > MAX_UNPACKED_BYTES:
        raise RuntimeError("This file is too large to compress here.")
    output, shrunk = io.BytesIO(), 0
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as target:
        for entry in entries:
            content = source.read(entry)
            extension = Path(entry.filename).suffix.lower()
            if "/media/" in entry.filename and extension in (".jpg", ".jpeg", ".png"):
                try:
                    with Image.open(io.BytesIO(content)) as picture:
                        kind = picture.format
                        if kind in ("JPEG", "PNG") and getattr(picture, "n_frames", 1) == 1 and picture.mode != "CMYK":
                            keep = {key: picture.info[key] for key in ("icc_profile", "exif") if key in picture.info}
                            picture.load()
                            smaller = picture.copy()
                            if smaller.mode == "P" and max(smaller.size) > side:
                                smaller = smaller.convert("RGBA")
                            smaller.thumbnail((side, side), Image.LANCZOS)  # the document keeps its own display size
                            encoded = io.BytesIO()
                            if kind == "JPEG":
                                smaller.save(encoded, "JPEG", quality=quality, optimize=True, **keep)
                            else:
                                smaller.save(encoded, "PNG", optimize=True, **keep)
                            if encoded.tell() < len(content) * 0.9:
                                content, shrunk = encoded.getvalue(), shrunk + 1
                except Exception:  # an unreadable picture stays as it was
                    pass
            target.writestr(entry.filename, content)
    out = output.getvalue()
    mime = {".docx": DOCX_MIME, ".pptx": PPTX_MIME, ".xlsx": XLSX_MIME}[Path(filename).suffix.lower()]
    if len(out) >= len(data):
        return data, mime, safe_filename(filename), size_change(len(data), len(out))
    note = f"{size_change(len(data), len(out))}. {shrunk} {'picture' if shrunk == 1 else 'pictures'} shrunk"
    return out, mime, f"{output_stem(filename)}_compressed{Path(filename).suffix.lower()}", note


def strip_image_metadata(files):
    out, mime, name = bundle_images(edit_images(files, lambda image, _kind: (image, {}), 95), "clean")
    return out, mime, name, "Location, camera and other metadata removed"


# ----------------------------------------------------------------------------
# Any file -> PDF, JPG or PNG
# ----------------------------------------------------------------------------
DOCUMENT_TO_PDF = {  # extension -> function(data, filename) -> PDF bytes
    ".pdf": lambda data, _name: data,
    ".docx": lambda data, _name: docx_to_pdf(data),
    ".xlsx": lambda data, _name: xlsx_to_pdf(data),
    ".csv": lambda data, _name: xlsx_to_pdf(csv_to_xlsx(data)[0]),
    ".txt": text_to_pdf,
    ".text": text_to_pdf,
    ".json": text_to_pdf,
    ".md": markdown_to_pdf,
    ".markdown": markdown_to_pdf,
    ".html": html_to_pdf,
    ".htm": html_to_pdf,
}


def file_to_pdf(filename, data):
    """Any supported document or picture -> PDF bytes."""
    extension = Path(filename).suffix.lower()
    if extension in IMG_EXT:
        return images_to_pdf([(filename, data)])[0]
    convert_document = DOCUMENT_TO_PDF.get(extension)
    if not convert_document:
        raise RuntimeError(f"'{safe_filename(filename)}' is not a document or picture that can be converted here.")
    return convert_document(data, filename)


def any_to_pdf(files):
    """Every file, in order, as one PDF."""
    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter()
    for filename, data in files:
        writer.append(PdfReader(io.BytesIO(file_to_pdf(filename, data))))
    if not writer.pages:
        raise RuntimeError("These files have no pages.")
    output = io.BytesIO()
    writer.write(output)
    name = f"{output_stem(files[0][0])}.pdf" if len(files) == 1 else "combined.pdf"
    pages = len(writer.pages)
    return output.getvalue(), PDF_MIME, name, f"{pages} {'page' if pages == 1 else 'pages'}, in the selected order"


def any_to_pictures(files, image_format):
    """One picture per page of every file; several pictures come as a ZIP."""
    extension, mime = ("jpg", "image/jpeg") if image_format == "jpeg" else ("png", "image/png")
    pictures = []  # (name without extension, bytes)
    stems = Counter(output_stem(filename) for filename, _ in files)
    for index, (filename, data) in enumerate(files, 1):
        base = output_stem(filename)
        if stems[base] > 1:
            base = f"{base}_{index}"
        if Path(filename).suffix.lower() in IMG_EXT:
            out, out_mime, _ = convert_images([(filename, data)], image_format, 90)
            if out_mime != "application/zip":
                pictures.append((base, out))
                continue
            with zipfile.ZipFile(io.BytesIO(out)) as archive:  # a multipage TIFF
                pictures.extend((f"{base}_page-{n:02d}", archive.read(item))
                                for n, item in enumerate(archive.namelist(), 1))
            continue
        pages = []
        for image in pdf_page_images(file_to_pdf(filename, data), 150):
            output = io.BytesIO()
            image.convert("RGB").save(output, image_format.upper(), dpi=(150, 150),
                                      **({"quality": 90} if image_format == "jpeg" else {}))
            pages.append(output.getvalue())
        if len(pages) == 1:
            pictures.append((base, pages[0]))
        else:
            pad = max(2, len(str(len(pages))))
            pictures.extend((f"{base}_page-{n:0{pad}d}", page) for n, page in enumerate(pages, 1))
    note = f"{len(pictures)} {extension.upper()} {'picture' if len(pictures) == 1 else 'pictures'}"
    if len(pictures) == 1:
        return pictures[0][1], mime, f"{pictures[0][0]}.{extension}", note
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_STORED) as archive:
        for name, picture in pictures:
            archive.writestr(f"{name}.{extension}", picture)
    name = output_stem(files[0][0]) if len(files) == 1 else "pictures"
    return output.getvalue(), "application/zip", f"{name}_{extension}.zip", note


def any_to_jpg(files):
    return any_to_pictures(files, "jpeg")


def any_to_png(files):
    return any_to_pictures(files, "png")


# ----------------------------------------------------------------------------
# More PDF tools: passwords, crop, embedded pictures
# ----------------------------------------------------------------------------
def only_file(files, extensions, label):
    if len(files) != 1:
        raise RuntimeError("Choose one file at a time.")
    need_extension(files[0][0], extensions, label)
    return files[0]


def pdf_result(writer, filename, suffix, note):
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), PDF_MIME, f"{output_stem(filename)}_{suffix}.pdf", note


def lock_pdf(files, password=""):
    from pypdf import PdfReader, PdfWriter

    filename, data = only_file(files, (".pdf",), "PDF")
    if not password:
        raise RuntimeError("Enter a password.")
    reader = PdfReader(io.BytesIO(data))
    if reader.is_encrypted:
        raise RuntimeError("This PDF already has a password. Remove it first.")
    writer = PdfWriter()
    writer.append(reader)
    writer.encrypt(password, algorithm="AES-256")
    return pdf_result(writer, filename, "locked", "Locked with your password (AES-256). Keep it; it cannot be recovered")


def unlock_pdf(files, password=""):
    from pypdf import PdfReader, PdfWriter

    filename, data = only_file(files, (".pdf",), "PDF")
    reader = PdfReader(io.BytesIO(data))
    if not reader.is_encrypted:
        raise RuntimeError("This PDF has no password.")
    if not reader.decrypt(password):
        raise RuntimeError("That password is not correct.")
    writer = PdfWriter()
    writer.append(reader)
    return pdf_result(writer, filename, "unlocked", "Password removed")


def crop_fractions(left, top, right, bottom):
    """Percentages to cut from each side -> fractions."""
    values = []
    for text in (left, top, right, bottom):
        try:
            value = float(str(text).strip() or 0)
        except ValueError as error:
            raise RuntimeError("Enter how much to cut as numbers from 0 to 90.") from error
        if not 0 <= value <= 90:
            raise RuntimeError("Enter how much to cut as numbers from 0 to 90.")
        values.append(value / 100)
    if not any(values):
        raise RuntimeError("Enter how much to cut from at least one side.")
    if values[0] + values[2] >= 0.95 or values[1] + values[3] >= 0.95:
        raise RuntimeError("That would cut away the whole page.")
    return values


def crop_pdf(files, left="", top="", right="", bottom=""):
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import RectangleObject

    filename, data = only_file(files, (".pdf",), "PDF")
    left, top, right, bottom = crop_fractions(left, top, right, bottom)
    writer = PdfWriter()
    writer.append(PdfReader(io.BytesIO(data)))
    for page in writer.pages:
        if page.rotation:
            page.transfer_rotation_to_content()  # so that "top" means the top you see
        box = page.cropbox
        width, height = float(box.width), float(box.height)
        page.cropbox = RectangleObject((
            float(box.left) + width * left, float(box.bottom) + height * bottom,
            float(box.right) - width * right, float(box.top) - height * top))
    return pdf_result(writer, filename, "cropped", "Edges hidden on every page; the hidden content is still in the file")


def pdf_pictures(files):
    """The pictures stored inside a PDF, as a ZIP."""
    from pypdf import PdfReader

    filename, data = only_file(files, (".pdf",), "PDF")
    seen, output = set(), io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for page in PdfReader(io.BytesIO(data)).pages:
            for index in range(len(page.images)):
                try:
                    picture = page.images[index]
                    content = picture.data
                except Exception:  # an encoding that cannot be decoded; keep the others
                    continue
                if content in seen:
                    continue
                seen.add(content)
                extension = Path(picture.name).suffix.lower() or ".png"
                archive.writestr(f"picture-{len(seen):03d}{extension}", content)
    if not seen:
        raise RuntimeError("No pictures were found inside this PDF.")
    return (output.getvalue(), "application/zip", f"{output_stem(filename)}_pictures.zip",
            f"{len(seen)} {'picture' if len(seen) == 1 else 'pictures'} found")


# ----------------------------------------------------------------------------
# More picture tools: GIF, crop, rotate, join
# ----------------------------------------------------------------------------
def open_pictures(files, longest_side):
    from PIL import Image, ImageOps

    pictures = []
    for filename, data in files:
        need_image(filename)
        try:
            with Image.open(io.BytesIO(data)) as source:
                picture = ImageOps.exif_transpose(source).convert("RGBA")
        except Exception as error:
            raise RuntimeError(f"Could not read '{safe_filename(filename)}' as an image.") from error
        picture.thumbnail((longest_side, longest_side), Image.LANCZOS)
        flat = Image.new("RGB", picture.size, "white")
        flat.paste(picture, mask=picture.getchannel("A"))
        pictures.append(flat)
    return pictures


def pictures_to_gif(files, seconds="0.5"):
    from PIL import Image, ImageOps

    if not 2 <= len(files) <= 100:
        raise RuntimeError("Choose from 2 to 100 pictures.")
    try:
        delay = min(max(float(seconds), 0.05), 10)
    except ValueError as error:
        raise RuntimeError("Enter the seconds per picture as a number.") from error
    pictures = open_pictures(files, 800)
    size = pictures[0].size
    frames = [ImageOps.pad(picture, size, Image.LANCZOS, color="white") for picture in pictures]
    output = io.BytesIO()
    frames[0].save(output, "GIF", save_all=True, append_images=frames[1:], duration=int(delay * 1000), loop=0)
    return output.getvalue(), "image/gif", "animation.gif", f"{len(frames)} pictures, {delay:g} seconds each"


def join_images(files, direction="vertical"):
    from PIL import Image

    if not 2 <= len(files) <= 50:
        raise RuntimeError("Choose from 2 to 50 pictures.")
    if direction not in ("vertical", "horizontal"):
        raise RuntimeError("Choose to join them downwards or side by side.")
    pictures = open_pictures(files, 4000)
    downwards = direction == "vertical"
    side = min(picture.width if downwards else picture.height for picture in pictures)
    sizes = [(side, max(1, round(p.height * side / p.width))) if downwards
             else (max(1, round(p.width * side / p.height)), side) for p in pictures]
    length = sum(size[1 if downwards else 0] for size in sizes)
    if side * length > 80_000_000 or length > 65_000:
        raise RuntimeError("The joined picture would be too large. Use fewer or smaller pictures.")
    sheet = Image.new("RGB", (side, length) if downwards else (length, side), "white")
    offset = 0
    for picture, size in zip(pictures, sizes):
        sheet.paste(picture.resize(size, Image.LANCZOS), (0, offset) if downwards else (offset, 0))
        offset += size[1 if downwards else 0]
    kind, extension, mime = (("JPEG", "jpg", "image/jpeg")
                             if all(name.lower().endswith((".jpg", ".jpeg", ".heic", ".heif")) for name, _ in files)
                             else ("PNG", "png", "image/png"))
    output = io.BytesIO()
    sheet.save(output, kind, **({"quality": 92} if kind == "JPEG" else {}))
    return output.getvalue(), mime, f"joined.{extension}", f"{len(pictures)} pictures joined"


def crop_images(files, left="", top="", right="", bottom=""):
    left, top, right, bottom = crop_fractions(left, top, right, bottom)

    def change(image, _kind):
        width, height = image.size
        return image.crop((round(width * left), round(height * top),
                           max(round(width * left) + 1, round(width * (1 - right))),
                           max(round(height * top) + 1, round(height * (1 - bottom))))), {}

    out, mime, name = bundle_images(edit_images(files, change, 95), "cropped")
    return out, mime, name, "Cropped"


def rotate_images(files, turn="90"):
    from PIL import Image

    turns = {"90": Image.Transpose.ROTATE_270, "180": Image.Transpose.ROTATE_180, "270": Image.Transpose.ROTATE_90,
             "flip-h": Image.Transpose.FLIP_LEFT_RIGHT, "flip-v": Image.Transpose.FLIP_TOP_BOTTOM}
    if turn not in turns:
        raise RuntimeError("Choose how to turn the picture.")
    out, mime, name = bundle_images(edit_images(files, lambda image, _kind: (image.transpose(turns[turn]), {}), 95),
                                    "rotated")
    return out, mime, name, "Turned"


# ----------------------------------------------------------------------------
# ZIP, data files, subtitles, QR codes
# ----------------------------------------------------------------------------
def unique_names(files):
    used = set()
    for filename, data in files:
        name, number = safe_filename(filename), 1
        while name.lower() in used:
            number += 1
            name = f"{output_stem(filename)}_{number}{Path(filename).suffix}"
        used.add(name.lower())
        yield name, data


def archive_library(name):
    import importlib

    try:
        return importlib.import_module(name)
    except ImportError as error:
        raise RuntimeError("Support for this archive type is missing. Install requirements.txt and restart.") from error


def make_zip(files, kind="zip", password=""):
    if kind not in ("zip", "7z"):
        raise RuntimeError("Choose ZIP or 7z.")
    output = io.BytesIO()
    if kind == "7z":
        py7zr = archive_library("py7zr")
        with py7zr.SevenZipFile(output, "w", password=password or None) as archive:
            if password:
                archive.set_encrypted_header(True)  # hides the file names as well
            for name, data in unique_names(files):
                archive.writestr(data, name)
    elif password:
        pyzipper = archive_library("pyzipper")
        with pyzipper.AESZipFile(output, "w", compression=pyzipper.ZIP_DEFLATED, encryption=pyzipper.WZ_AES) as archive:
            archive.setpassword(password.encode("utf-8"))
            for name, data in unique_names(files):
                archive.writestr(name, data)
    else:
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, data in unique_names(files):
                archive.writestr(name, data)
    note = f"{len(files)} {'file' if len(files) == 1 else 'files'} packed"
    if password:
        note += " and locked with AES-256"
        if kind == "zip":
            note += ". Windows needs 7-Zip or similar to open it"
    mime = "application/x-7z-compressed" if kind == "7z" else "application/zip"
    return output.getvalue(), mime, f"files.{kind}", note


def archive_path(name):
    """An entry name that cannot climb out of the folder it is unpacked into."""
    parts = [part for part in re.split(r"[\\/]+", name) if part not in ("", ".", "..") and ":" not in part]
    return "/".join(parts) or "file"


def unpack_archive(files, password=""):
    """A 7z, or a ZIP with a password -> a plain ZIP of the same files, which the page can list."""
    filename, data = only_file(files, (".zip", ".7z"), "ZIP or 7z")
    too_big = RuntimeError("This archive unpacks to too much data to open here.")
    found = []
    try:
        if filename.lower().endswith(".7z"):
            py7zr = archive_library("py7zr")
            with py7zr.SevenZipFile(io.BytesIO(data), password=password or None) as archive:
                if archive.needs_password() and not password:
                    raise RuntimeError("This archive is locked. Enter its password.")
                listing = [item for item in archive.list() if not item.is_directory]
                if len(listing) > MAX_ARCHIVE_ENTRIES or sum(item.uncompressed or 0 for item in listing) > MAX_UNPACKED_BYTES:
                    raise too_big
                memory = archive_library("py7zr.io").BytesIOFactory(MAX_UNPACKED_BYTES)  # nothing is written to disk
                archive.extractall(factory=memory)
                for item in listing:
                    product = memory.products.get(item.filename)
                    if product is not None:
                        product.seek(0)
                        found.append((item.filename, product.read()))
        else:
            pyzipper = archive_library("pyzipper")
            with pyzipper.AESZipFile(io.BytesIO(data)) as archive:
                listing = [item for item in archive.infolist() if not item.is_dir()]
                if len(listing) > MAX_ARCHIVE_ENTRIES or sum(item.file_size for item in listing) > MAX_UNPACKED_BYTES:
                    raise too_big
                if any(item.flag_bits & 1 for item in listing):
                    if not password:
                        raise RuntimeError("This archive is locked. Enter its password.")
                    archive.setpassword(password.encode("utf-8"))
                found = [(item.filename, archive.read(item)) for item in listing]
    except RuntimeError as error:
        if "password" in str(error).lower() and "Enter its password" not in str(error):
            raise RuntimeError("That password is not correct.") from error
        raise
    except Exception as error:
        if not password and type(error).__name__ == "PasswordRequired":
            raise RuntimeError("This archive is locked. Enter its password.") from error
        raise RuntimeError("Could not open this archive. Check the password; it may also be damaged.") from error
    if not found:
        raise RuntimeError("This archive has no files.")
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as plain:
        for name, content in unique_paths(found):
            plain.writestr(name, content)
    return output.getvalue(), "application/zip", f"{output_stem(filename)}_unpacked.zip", f"{len(found)} files unpacked"


def unique_paths(entries):
    used = set()
    for name, content in entries:
        path, number = archive_path(name), 1
        while path.lower() in used:
            number += 1
            path = f"{number}_{archive_path(name)}"
        used.add(path.lower())
        yield path, content


def delimited_rows(data, delimiter=None):
    text = decode_document(data)
    if delimiter is None:
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = csv.reader(io.StringIO(text), dialect)
    else:
        rows = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = [row for row in rows if any(cell.strip() for cell in row)]
    if not rows:
        raise RuntimeError("This file has no rows.")
    return rows


def rows_to_text(rows, delimiter):
    output = io.StringIO()
    csv.writer(output, delimiter=delimiter).writerows(rows)
    return output.getvalue().encode("utf-8-sig")


def parse_xml(data):
    from xml.etree import ElementTree

    # Entity definitions can expand a tiny file into gigabytes, so documents that declare any are refused.
    if re.search(r"<!ENTITY", decode_document(data), re.IGNORECASE):
        raise RuntimeError("XML files that define their own entities are not accepted.")
    try:
        return ElementTree.fromstring(data)
    except ElementTree.ParseError as error:
        raise RuntimeError("This file is not valid XML.") from error


def xml_to_object(element):
    result = {f"@{key}": value for key, value in element.attrib.items()}
    for child in element:
        value = xml_to_object(child)
        if child.tag not in result:
            result[child.tag] = value
        elif isinstance(result[child.tag], list):
            result[child.tag].append(value)
        else:
            result[child.tag] = [result[child.tag], value]
    text = (element.text or "").strip()
    if not result:
        return text
    if text:
        result["#text"] = text
    return result


def object_to_xml(value):
    from xml.etree import ElementTree

    def tag(name):
        name = re.sub(r"[^\w.-]", "_", str(name)) or "item"
        return name if re.match(r"[^\W\d]", name) else f"_{name}"

    def clean_text(item):
        text = "" if item is None else str(item).lower() if isinstance(item, bool) else str(item)
        return re.sub("[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]", "", text)

    def fill(element, item):
        if isinstance(item, dict):
            for key, child in item.items():
                if str(key).startswith("@"):
                    element.set(tag(str(key)[1:]), clean_text(child))
                elif key == "#text":
                    element.text = clean_text(child)
                else:
                    for entry in child if isinstance(child, list) else [child]:
                        fill(ElementTree.SubElement(element, tag(key)), entry)
        elif isinstance(item, list):
            for entry in item:
                fill(ElementTree.SubElement(element, "item"), entry)
        else:
            element.text = clean_text(item)

    if isinstance(value, dict) and len(value) == 1 and not isinstance(next(iter(value.values())), list):
        name, value = next(iter(value.items()))
    else:
        name = "root"
    root = ElementTree.Element(tag(name))
    fill(root, value)
    ElementTree.indent(root)
    return ElementTree.tostring(root, encoding="utf-8", xml_declaration=True)


def convert_data(files, target="csv"):
    filename, data = only_file(files, (".csv", ".tsv", ".json", ".xml"), "CSV, TSV, JSON, or XML")
    source = Path(filename).suffix.lower()[1:]
    target = target.lower()
    if source in ("csv", "tsv") and target in ("csv", "tsv", "json", "xlsx") and source != target:
        rows = delimited_rows(data, "\t" if source == "tsv" else None)
        if target == "xlsx":
            out, mime = csv_to_xlsx(rows_to_text(rows, ","))[0], XLSX_MIME
        elif target == "json":
            columns = [name.strip() or f"Column {index + 1}" for index, name in enumerate(rows[0])]
            records = [dict(zip(columns, row)) for row in rows[1:]]
            out, mime = json.dumps(records, ensure_ascii=False, indent=2).encode(), "application/json"
        else:
            out = rows_to_text(rows, "\t" if target == "tsv" else ",")
            mime = "text/tab-separated-values" if target == "tsv" else "text/csv"
    elif source == "xml" and target == "json":
        root = parse_xml(data)
        out = json.dumps({root.tag: xml_to_object(root)}, ensure_ascii=False, indent=2).encode()
        mime = "application/json"
    elif source == "json" and target == "xml":
        try:
            value = json.loads(decode_document(data))
        except json.JSONDecodeError as error:
            raise RuntimeError("This file is not valid JSON.") from error
        out, mime = object_to_xml(value), "application/xml"
    else:
        raise RuntimeError(f"{source.upper()} cannot be turned into {target.upper()} here.")
    return out, mime, f"{output_stem(filename)}.{target}", f"Saved as {target.upper()}"


CUE_TIME = re.compile(r"((?:\d+:)?\d{1,2}:\d{2})[,.](\d{3})\s*-->\s*((?:\d+:)?\d{1,2}:\d{2})[,.](\d{3})")


def convert_subtitles(files):
    """SRT -> WebVTT, or WebVTT -> SRT."""
    filename, data = only_file(files, (".srt", ".vtt"), "SRT or VTT subtitle")
    to_vtt = filename.lower().endswith(".srt")
    mark = "." if to_vtt else ","

    def stamp(clock, thousandths):
        parts = clock.split(":")
        hours, minutes, seconds = [0] * (3 - len(parts)) + [int(part) for part in parts]
        return f"{hours:02d}:{minutes:02d}:{seconds:02d}{mark}{thousandths}"

    cues = []
    for block in re.split(r"\n[ \t]*\n", decode_document(data).replace("\r\n", "\n").replace("\r", "\n")):
        lines = block.strip("\n").split("\n")
        for index, line in enumerate(lines):
            found = CUE_TIME.search(line)
            if found:
                cues.append((f"{stamp(found[1], found[2])} --> {stamp(found[3], found[4])}", lines[index + 1:]))
                break
    if not cues:
        raise RuntimeError("No subtitle timings were found in this file.")
    if to_vtt:
        text = "WEBVTT\n\n" + "".join(f"{time_line}\n" + "\n".join(lines) + "\n\n" for time_line, lines in cues)
    else:
        text = "".join(f"{number}\n{time_line}\n" + "\n".join(lines) + "\n\n"
                       for number, (time_line, lines) in enumerate(cues, 1))
    extension = "vtt" if to_vtt else "srt"
    mime = "text/vtt; charset=utf-8" if to_vtt else "application/x-subrip"
    return text.encode("utf-8"), mime, f"{output_stem(filename)}.{extension}", f"{len(cues)} subtitles converted"


def make_qr(files, kind="png"):
    """The "file" is the text or link to put in the code."""
    try:
        import qrcode
        import qrcode.image.svg
    except ImportError as error:
        raise RuntimeError("QR code support is missing. Install requirements.txt and restart.") from error

    text = files[0][1].decode("utf-8", "replace").strip()
    if not text:
        raise RuntimeError("Type the text or link first.")
    if len(text) > 1500:
        raise RuntimeError("A QR code can hold up to 1500 characters here.")
    if kind not in ("png", "svg"):
        raise RuntimeError("Choose PNG or SVG.")
    code = qrcode.QRCode(box_size=12, border=4, error_correction=qrcode.constants.ERROR_CORRECT_M)
    code.add_data(text)
    output = io.BytesIO()
    if kind == "svg":
        code.make_image(image_factory=qrcode.image.svg.SvgPathFillImage).save(output)
    else:
        code.make_image(fill_color="black", back_color="white").save(output, "PNG")
    mime = "image/svg+xml" if kind == "svg" else "image/png"
    return output.getvalue(), mime, f"qr-code.{kind}", "Scan it once to check it before you print it"


# ----------------------------------------------------------------------------
# E-books (EPUB is a ZIP of web pages)
# ----------------------------------------------------------------------------
MAX_EPUB_BYTES = 60 * 1024 * 1024  # unpacked text; guards against ZIP bombs


def epub_chapters(data):
    """-> the HTML of every chapter, in reading order."""
    import posixpath

    try:
        archive = zipfile.ZipFile(io.BytesIO(data))
        container = parse_xml(archive.read("META-INF/container.xml"))
        package_path = next(item.get("full-path") for item in container.iter() if item.tag.endswith("rootfile"))
        package = parse_xml(archive.read(package_path))
        manifest = {item.get("id"): item.get("href") for item in package.iter() if item.tag.endswith("}item")}
        order = [item.get("idref") for item in package.iter() if item.tag.endswith("}itemref")]
        names = [posixpath.normpath(posixpath.join(posixpath.dirname(package_path), unquote(manifest[ref])))
                 for ref in order if ref in manifest]
        if sum(archive.getinfo(name).file_size for name in names) > MAX_EPUB_BYTES:
            raise RuntimeError("This e-book is too large to convert.")
        chapters = [decode_document(archive.read(name)) for name in names]
    except (zipfile.BadZipFile, KeyError, StopIteration) as error:
        raise RuntimeError("This file is not a readable EPUB e-book. Locked (DRM) books cannot be opened.") from error
    bodies = []
    for chapter in chapters:
        found = re.search(r"<body[^>]*>(.*)</body>", chapter, re.IGNORECASE | re.DOTALL)
        body = found[1] if found else chapter
        if re.sub(r"<[^>]+>|\s", "", body):
            bodies.append(body)
    if not bodies:
        raise RuntimeError("No text was found in this e-book.")
    return bodies


def epub_to_pdf(data):
    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter()
    for body in epub_chapters(data):
        body = re.sub(r"<(?:img|image|svg|link|style|script)\b[^>]*>", "", body, flags=re.IGNORECASE)
        writer.append(PdfReader(io.BytesIO(html_to_pdf(body.encode("utf-8"), "chapter.html"))))
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue()


def epub_to_text(files):
    from html.parser import HTMLParser

    filename, data = only_file(files, (".epub",), "EPUB")

    class Reader(HTMLParser):
        def __init__(self):
            super().__init__()
            self.parts, self.skip = [], 0

        def handle_starttag(self, tag, attrs):
            if tag in ("script", "style"):
                self.skip += 1
            elif tag in ("p", "div", "br", "li", "h1", "h2", "h3", "h4", "tr"):
                self.parts.append("\n")

        def handle_endtag(self, tag):
            if tag in ("script", "style"):
                self.skip -= 1

        def handle_data(self, data):
            if not self.skip:
                self.parts.append(data)

    chapters = []
    for body in epub_chapters(data):
        reader = Reader()
        reader.feed(body)
        chapters.append(re.sub(r"\n\s*\n+", "\n\n", "".join(reader.parts)).strip())
    return ("\n\n".join(chapters).encode("utf-8"), "text/plain; charset=utf-8", f"{output_stem(filename)}.txt",
            "Text only; pictures and layout are not kept")


# ----------------------------------------------------------------------------
# PowerPoint, old Office and OpenDocument files (LibreOffice)
# ----------------------------------------------------------------------------
OFFICE_EXT = (".pptx", ".ppt", ".doc", ".xls", ".odt", ".ods", ".odp", ".rtf")
OFFICE_SLOTS = threading.BoundedSemaphore(2)
OFFICE_TIMEOUT_SECONDS = 180
# Uploads are untrusted: no macros, no linked content, and any web request goes to a closed port.
OFFICE_SETTINGS = (
    ("Office.Common/Security/Scripting", "DisableMacrosExecution", "true"),
    ("Office.Common/Security/Scripting", "MacroSecurityLevel", "3"),
    ("Office.Common/Security/Scripting", "BlockUntrustedRefererLinks", "true"),
    ("Office.Writer/Content/Update", "Link", "0"),
    ("Office.Calc/Content/Update", "Link", "1"),
    ("Inet/Settings", "ooInetProxyType", "2"),
    ("Inet/Settings", "ooInetHTTPProxyName", "127.0.0.1"),
    ("Inet/Settings", "ooInetHTTPProxyPort", "9"),
    ("Inet/Settings", "ooInetHTTPSProxyName", "127.0.0.1"),
    ("Inet/Settings", "ooInetHTTPSProxyPort", "9"),
)


def office_path():
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for candidate in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                      "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.isfile(candidate):
            return candidate
    return None


def office_to_pdf(data, filename):
    program = office_path()
    if not program:
        raise RuntimeError("These files need LibreOffice, which is not installed on this computer.")
    extension = Path(filename).suffix.lower()
    if extension not in OFFICE_EXT:
        raise RuntimeError("Choose a PowerPoint, old Office, or OpenDocument file.")
    if not data:
        raise RuntimeError("This file is empty.")
    if not OFFICE_SLOTS.acquire(timeout=60):
        raise RuntimeError("Other documents are being converted. Try again in a moment.")
    try:
        with tempfile.TemporaryDirectory(prefix="office_", ignore_cleanup_errors=True) as folder:
            folder = Path(folder)
            (folder / "profile" / "user").mkdir(parents=True)
            items = "".join(
                f'<item oor:path="/org.openoffice.{path}"><prop oor:name="{name}" oor:op="fuse">'
                f"<value>{value}</value></prop></item>" for path, name, value in OFFICE_SETTINGS)
            (folder / "profile" / "user" / "registrymodifications.xcu").write_text(
                '<?xml version="1.0" encoding="UTF-8"?>'
                f'<oor:items xmlns:oor="http://openoffice.org/2001/registry">{items}</oor:items>', "utf-8")
            source = folder / f"input{extension}"
            source.write_bytes(data)
            blocked = "http://127.0.0.1:9"
            environment = {**os.environ, "HOME": str(folder), "http_proxy": blocked, "https_proxy": blocked,
                           "HTTP_PROXY": blocked, "HTTPS_PROXY": blocked, "no_proxy": "", "NO_PROXY": ""}
            process = subprocess.Popen(
                [program, f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless", "--norestore",
                 "--convert-to", "pdf", "--outdir", str(folder / "out"), str(source)],
                env=environment, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                start_new_session=os.name != "nt", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            try:
                process.wait(OFFICE_TIMEOUT_SECONDS)
            except subprocess.TimeoutExpired as error:
                if os.name == "nt":
                    process.kill()
                else:
                    os.killpg(process.pid, 9)  # soffice starts a second process that would otherwise live on
                process.wait()
                raise RuntimeError("This document took too long to convert.") from error
            target = folder / "out" / "input.pdf"
            if not target.is_file() or not target.stat().st_size:
                raise RuntimeError("This document could not be read. It may be damaged or password protected.")
            return target.read_bytes()
    finally:
        OFFICE_SLOTS.release()


def office_files_to_pdf(files):
    filename, data = only_file(files, OFFICE_EXT, "PowerPoint, old Office, or OpenDocument")
    return office_to_pdf(data, filename), PDF_MIME, f"{output_stem(filename)}.pdf", "Converted with LibreOffice"


DOCUMENT_TO_PDF.update({extension: office_to_pdf for extension in OFFICE_EXT})
DOCUMENT_TO_PDF.update({
    ".epub": lambda data, _name: epub_to_pdf(data),
    ".tsv": lambda data, _name: xlsx_to_pdf(csv_to_xlsx(data)[0]),
    ".xml": text_to_pdf,
    ".srt": text_to_pdf,
    ".vtt": text_to_pdf,
})


MEDIA_ROUTES = {  # path -> (takes several files, function, {argument: (header, default)})
    "/api/video-convert": (False, convert_video, {"extension": ("X-Format", "mp4")}),
    "/api/video-compress": (False, compress_video, {"level": ("X-Level", "recommended"), "target": ("X-Target", "")}),
    "/api/video-compress-gif": (False, compress_gif, {"level": ("X-Level", "recommended")}),
    "/api/audio-compress": (False, compress_audio, {"level": ("X-Level", "recommended")}),
    "/api/video-gif": (False, video_to_gif, {"start": ("X-Start", ""), "length": ("X-Length", "5"),
                                             "width": ("X-Width", "480"), "fps": ("X-Fps", "10")}),
    "/api/video-trim": (False, trim_video, {"start": ("X-Start", ""), "end": ("X-End", "")}),
    "/api/video-mute": (False, mute_video, {}),
    "/api/audio-convert": (False, convert_audio, {"extension": ("X-Format", "mp3"), "bitrate": ("X-Bitrate", "192")}),
    "/api/audio-trim": (False, trim_audio, {"start": ("X-Start", ""), "end": ("X-End", "")}),
    "/api/image-resize": (True, resize_images, {"width": ("X-Width", ""), "height": ("X-Height", "")}),
    "/api/image-compress": (True, compress_images, {"level": ("X-Level", "recommended"), "target": ("X-Target", "")}),
    "/api/office-compress": (True, compress_office, {"level": ("X-Level", "recommended")}),
    "/api/unpack": (True, unpack_archive, {"password": ("X-Password", "")}),
    "/api/image-strip": (True, strip_image_metadata, {}),
    "/api/any-to-pdf": (True, any_to_pdf, {}),
    "/api/any-to-jpg": (True, any_to_jpg, {}),
    "/api/any-to-png": (True, any_to_png, {}),
    "/api/lock-pdf": (True, lock_pdf, {"password": ("X-Password", "")}),
    "/api/unlock-pdf": (True, unlock_pdf, {"password": ("X-Password", "")}),
    "/api/crop-pdf": (True, crop_pdf, {side: (f"X-{side.title()}", "") for side in ("left", "top", "right", "bottom")}),
    "/api/pdf-pictures": (True, pdf_pictures, {}),
    "/api/pictures-to-gif": (True, pictures_to_gif, {"seconds": ("X-Seconds", "0.5")}),
    "/api/image-join": (True, join_images, {"direction": ("X-Direction", "vertical")}),
    "/api/image-crop": (True, crop_images,
                        {side: (f"X-{side.title()}", "") for side in ("left", "top", "right", "bottom")}),
    "/api/image-rotate": (True, rotate_images, {"turn": ("X-Turn", "90")}),
    "/api/zip": (True, make_zip, {"kind": ("X-Format", "zip"), "password": ("X-Password", "")}),
    "/api/data": (True, convert_data, {"target": ("X-Format", "csv")}),
    "/api/subtitles": (True, convert_subtitles, {}),
    "/api/qr": (True, make_qr, {"kind": ("X-Format", "png")}),
    "/api/epub-to-text": (True, epub_to_text, {}),
    "/api/office-to-pdf": (True, office_files_to_pdf, {}),
    "/api/video-join": (False, join_videos, {"sizes": ("X-Sizes", "")}),
    "/api/video-rotate": (False, rotate_video, {"turn": ("X-Turn", "90")}),
    "/api/video-speed": (False, change_speed, {"speed": ("X-Speed", "2")}),
    "/api/video-frames": (False, video_frames, {"every": ("X-Every", "5")}),
    "/api/audio-join": (False, join_audio, {"sizes": ("X-Sizes", ""), "extension": ("X-Format", "mp3")}),
    "/api/audio-volume": (False, change_volume, {"change": ("X-Change", "loudness")}),
}


# ----------------------------------------------------------------------------
# Web UI
# ----------------------------------------------------------------------------
PAGE = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light dark">
<script>try{if(localStorage.getItem("qilvestoir-theme")==="dark")document.documentElement.dataset.theme="dark"}catch(e){}</script>
<link rel="icon" href="data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyNDAgMjQwIj48Y2lyY2xlIGN4PSIxMjAiIGN5PSIxMjAiIHI9IjEyMCIgZmlsbD0iIzBFMkIyMiIvPjxnIHRyYW5zZm9ybT0idHJhbnNsYXRlKC0yLDgpIj48Y2lyY2xlIGN4PSIxMjAiIGN5PSIxMTIiIHI9IjUyIiBmaWxsPSJub25lIiBzdHJva2U9IiNGMkY4RjUiIHN0cm9rZS13aWR0aD0iMjQiLz48cGF0aCBkPSJNMTMwLjMgMTIyLjMgTDE1MS41IDEyMy43IEwxODQgMTc2IEwxMzEuNyAxNDMuNSBaIiBmaWxsPSIjNEZENkEwIiBzdHJva2U9IiMwRTJCMjIiIHN0cm9rZS13aWR0aD0iNSIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPjwvZz48L3N2Zz4=">
<title>Qilvestoir — Never leaves the room.</title>
<style>
:root{
  --pine:#0e2b22;--mint:#4fd6a0;--pale:#f2f8f5;
  --bg:#f2f8f5;--surface:#ffffff;--surface-2:#e8f1ed;--text:#0e2b22;--muted:#52685f;
  --line:rgba(14,43,34,.12);--line-strong:rgba(14,43,34,.26);
  --accent:#4fd6a0;--accent-ink:#0b6b4c;--accent-soft:rgba(79,214,160,.18);
  --danger:#9e2f3d;--danger-soft:#fbe9ec;--success:#12694a;--success-soft:#dcf3e8;
  --primary:#4fd6a0;--primary-text:#0e2b22;
  --shadow:0 1px 2px rgba(14,43,34,.05),0 10px 30px rgba(14,43,34,.08);
  --shadow-lift:0 2px 4px rgba(14,43,34,.06),0 16px 36px rgba(14,43,34,.14);
  --ease-out:cubic-bezier(.23,1,.32,1);--theme-duration:180ms;
  --display:Sora,Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",system-ui,sans-serif;
  --mono:"JetBrains Mono",ui-monospace,SFMono-Regular,Consolas,monospace;
  --r-card:24px;--r-panel:20px;--r-pill:999px
}
html[data-theme="dark"]{
  --bg:#0e2b22;--surface:#123a2e;--surface-2:#184a3a;--text:#f2f8f5;--muted:#a3c0b5;
  --line:rgba(242,248,245,.12);--line-strong:rgba(242,248,245,.26);
  --accent:#4fd6a0;--accent-ink:#7fe6c0;--accent-soft:rgba(79,214,160,.14);
  --danger:#ff9da8;--danger-soft:rgba(158,47,61,.28);--success:#7fe6c0;--success-soft:rgba(18,105,74,.32);
  --primary:#4fd6a0;--primary-text:#0e2b22;
  --shadow:0 1px 2px rgba(0,0,0,.3),0 10px 30px rgba(0,0,0,.28);
  --shadow-lift:0 2px 4px rgba(0,0,0,.35),0 18px 40px rgba(0,0,0,.45)
}
/* One slice of the Qilvestoir palette per tool group. */
[data-group="any"]{--g1:#0e2b22;--on-g:#4fd6a0;--g-ink:#0b6147}
[data-group="convert"]{--g1:#0d4f3d;--on-g:#f2f8f5;--g-ink:#0b6b4c}
[data-group="edit"]{--g1:#155e69;--on-g:#f2f8f5;--g-ink:#125c68}
[data-group="compress"]{--g1:#0f3d33;--on-g:#8feccb;--g-ink:#0d5a45}
[data-group="combine"]{--g1:#3f6a52;--on-g:#f2f8f5;--g-ink:#355c45}
[data-group="protect"]{--g1:#22384a;--on-g:#bfe9da;--g-ink:#294558}
html[data-theme="dark"] [data-group="any"]{--g1:#1c7357;--g-ink:#7fe6c0}
html[data-theme="dark"] [data-group="convert"]{--g1:#16785a;--g-ink:#8ae8c4}
html[data-theme="dark"] [data-group="edit"]{--g1:#1f7280;--g-ink:#93d6df}
html[data-theme="dark"] [data-group="compress"]{--g1:#17624f;--g-ink:#6eddb3}
html[data-theme="dark"] [data-group="combine"]{--g1:#4a7d60;--g-ink:#abd9bb}
html[data-theme="dark"] [data-group="protect"]{--g1:#2c4a60;--g-ink:#a7cbe0}

*{box-sizing:border-box}
[hidden]{display:none!important}
html{min-width:320px;background:var(--bg)}
body{margin:0;min-height:100vh;color:var(--text);background:var(--bg);font:15px/1.5 Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",system-ui,sans-serif}
button,input,select{font:inherit;color:inherit}
button,a{-webkit-tap-highlight-color:transparent;touch-action:manipulation}
button{cursor:pointer}
button:disabled{cursor:default;opacity:.45}
button:not(:disabled),a{transition:transform 160ms var(--ease-out),background-color 160ms ease,border-color 160ms ease,box-shadow 160ms ease,color 160ms ease}
button:not(:disabled):active,a:active{transform:scale(.98)}
:focus-visible{outline:3px solid var(--accent-ink);outline-offset:3px}
/* Scrollbars */
@supports not selector(::-webkit-scrollbar){
  *{scrollbar-width:thin;scrollbar-color:var(--accent-ink) color-mix(in srgb,var(--accent) 16%,transparent)}
  html{scrollbar-color:var(--accent-ink) transparent}
}
::-webkit-scrollbar{width:12px;height:12px}
::-webkit-scrollbar-track{background:transparent}
::-webkit-scrollbar-thumb{background:color-mix(in srgb,var(--accent-ink) 42%,transparent);border:3px solid transparent;border-radius:999px;background-clip:padding-box}
::-webkit-scrollbar-thumb:hover{background:var(--accent);background-clip:padding-box}
::-webkit-scrollbar-thumb:active{background:var(--accent-ink);background-clip:padding-box}
::-webkit-scrollbar-corner{background:transparent}
::-webkit-scrollbar-button{display:none}
h1,h2,h3,p{margin:0}
.svg-sprite{position:absolute;width:0;height:0;overflow:hidden}
.icon{width:20px;height:20px;display:block;flex:none;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
.badge{display:grid;place-items:center;flex:none;width:40px;height:40px;border-radius:50%;background:var(--g1);color:var(--on-g)}

/* Top bar */
.topbar{position:sticky;top:0;z-index:20;background:color-mix(in srgb,var(--bg) 86%,transparent);backdrop-filter:blur(18px) saturate(160%);border-bottom:1px solid var(--line)}
.topbar::before{content:"";display:block;height:3px;background:var(--accent)}
.topbar-inner{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,440px) minmax(0,1fr);align-items:center;gap:18px;max-width:1240px;margin:0 auto;padding:11px 24px}
.brand{display:flex;align-items:center;gap:12px;justify-self:start;min-width:0;color:inherit;text-decoration:none}
.brand-mark{position:relative;display:grid;align-items:center;height:40px;flex:none}
.brand-svg{display:block;grid-area:1/1;height:40px;width:auto;transition:opacity var(--theme-duration) var(--ease-out),transform var(--theme-duration) var(--ease-out)}
.brand-svg-dark{opacity:0;transform:scale(.96)}
html[data-theme="dark"] .brand-svg-light{opacity:0;transform:scale(.96)}
html[data-theme="dark"] .brand-svg-dark{opacity:1;transform:scale(1)}
.search{position:relative;min-width:0}
.search .icon{position:absolute;left:14px;top:50%;width:17px;height:17px;transform:translateY(-50%);color:var(--muted);pointer-events:none}
.tool-search{width:100%;height:42px;padding:8px 42px;border:1px solid var(--line);border-radius:999px;background:var(--surface);color:var(--text);font-size:13.5px}
.tool-search::placeholder{color:var(--muted)}
.search kbd{position:absolute;right:12px;top:50%;transform:translateY(-50%);padding:1px 8px;border:1px solid var(--line);border-radius:var(--r-pill);color:var(--muted);font:11px/1.5 var(--mono);pointer-events:none}
.topbar-actions{display:flex;align-items:center;justify-content:flex-end;gap:8px;justify-self:end}
.privacy-pill{display:flex;align-items:center;gap:7px;height:38px;padding:0 13px;border-radius:999px;background:var(--accent-soft);color:var(--accent-ink);font-size:12px;font-weight:650;white-space:nowrap}
.privacy-pill .icon{width:15px;height:15px}
.icon-button{display:grid;place-items:center;flex:none;width:34px;height:34px;padding:0;border:0;border-radius:50%;background:transparent;color:var(--muted)}
.icon-button .icon{width:17px;height:17px}
.icon-button.danger{color:var(--danger)}
.theme-toggle,.quit-toggle{width:38px;height:38px;border:1px solid var(--line);border-radius:999px;background:var(--surface)}
.theme-toggle .icon{grid-area:1/1;transition:opacity var(--theme-duration) var(--ease-out),transform var(--theme-duration) var(--ease-out)}
.theme-toggle .sun{opacity:0;transform:rotate(-24deg) scale(.82)}
html[data-theme="dark"] .theme-toggle .moon{opacity:0;transform:rotate(24deg) scale(.82)}
html[data-theme="dark"] .theme-toggle .sun{opacity:1;transform:none}

.page{max-width:1240px;margin:0 auto;padding:0 24px 56px}
.visually-hidden{position:absolute;width:1px;height:1px;margin:-1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}
#home{max-width:960px;margin:0 auto;padding-top:22px}
.drop-hero{display:flex;flex-direction:column;align-items:center;justify-content:center;min-height:clamp(290px,46vh,430px);margin-bottom:26px;padding:36px 20px;border:2px solid transparent;border-radius:var(--r-card);background:transparent;text-align:center;cursor:pointer;transition:background-color 180ms ease,border-color 180ms ease}
.drop-hero.over{border-style:dashed;border-color:var(--accent);background:color-mix(in srgb,var(--g1) 7%,var(--surface))}
.drop-hero .drop-icon{width:76px;height:76px;margin:0 0 20px}
.drop-hero .drop-icon .icon{width:32px;height:32px}
.drop-hero h2{margin-bottom:26px;font:600 clamp(24px,3vw,30px)/1.25 var(--display);letter-spacing:-.015em}
.drop-hero .hero-choose{min-height:50px;padding:13px 28px;border-color:var(--line-strong);background:var(--surface);box-shadow:var(--shadow);font-size:14px}
.drop-hero .hero-choose .icon{width:19px;height:19px}
.choice-title{display:flex;align-items:center;gap:7px;width:100%;font-size:12px;font-weight:700;color:var(--muted)}
.choice-title .icon{width:15px;height:15px}
.choice-grid{display:flex;flex-wrap:wrap;gap:8px;width:100%}
.choice{min-width:92px}
.size-choice{display:grid;gap:8px;width:100%}
#modeTabs{margin-bottom:14px}
#level:disabled{opacity:.5;cursor:not-allowed}
.size[aria-pressed="true"]{border-color:var(--accent);background:color-mix(in srgb,var(--g1) 18%,var(--surface))}
#targetSize{width:120px;min-height:42px;padding:9px 14px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface);color:var(--text)}
.choice:disabled{opacity:.55;cursor:default}

/* Home */
/* with a group open, the drop box makes room for its tools */
#home.has-open .drop-hero{min-height:0;padding:4px 20px 20px}
#home.has-open .drop-hero .drop-icon{display:none}
#home.has-open .drop-hero h2{margin-bottom:14px;font-size:20px}
.group-cards{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:10px;margin-bottom:16px}
.group-card{display:grid;grid-template-columns:auto auto;justify-content:center;align-content:center;align-items:center;column-gap:11px;min-width:0;padding:12px 16px;border:1px solid var(--line);border-radius:var(--r-pill);text-align:left;background:color-mix(in srgb,var(--g1) 7%,var(--surface));box-shadow:var(--shadow);color:var(--text)}
.group-card strong{font:600 15px/1.3 var(--display)}
.group-card small{color:var(--muted);font-size:12px}
.group-card .badge{grid-row:span 2;width:36px;height:36px}
.group-card[aria-expanded="true"]{border-color:var(--text);box-shadow:inset 0 0 0 1px var(--text),var(--shadow-lift)}
@media(max-width:860px){
  .group-card{display:flex;flex-direction:column;gap:6px;border-radius:var(--r-panel);text-align:center}
}
.groups{display:grid;gap:20px}
.group{position:relative;overflow:hidden;padding:24px;border:1px solid var(--line);border-radius:var(--r-card);background:var(--surface);box-shadow:var(--shadow)}
.group-head{position:relative;display:flex;align-items:center;gap:12px;margin-bottom:16px}
.group-head h2{font:600 18px/1.3 var(--display);letter-spacing:-.01em}
.tool-grid{position:relative;display:grid;grid-template-columns:repeat(auto-fill,minmax(126px,1fr));gap:10px}
.tool-card{display:flex;flex-direction:column;align-items:center;gap:10px;min-width:0;padding:16px 8px 13px;border:1px solid var(--line);border-radius:var(--r-panel);background:var(--surface);color:var(--text);font-size:12.5px;font-weight:600;line-height:1.3;text-align:center;text-decoration:none}
.tool-card .badge{width:46px;height:46px}
.tool-card .badge .icon{width:23px;height:23px}
.empty{padding:48px 20px;border:1px dashed var(--line-strong);border-radius:var(--r-card);color:var(--muted);text-align:center}
.empty .icon{display:inline-block;vertical-align:-4px;width:20px;height:20px;margin-right:8px}

/* Tool view */
.tool-view{display:grid;grid-template-columns:232px minmax(0,1fr);align-items:start;gap:20px;padding-top:22px}
.rail{position:sticky;top:92px;display:flex;flex-direction:column;gap:12px;max-height:calc(100vh - 114px)}
.back{display:inline-flex;align-items:center;gap:9px;min-height:40px;padding:8px 16px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface);color:var(--text);font-size:13px;font-weight:620;text-decoration:none}
.back .icon{width:17px;height:17px}
.rail-box{min-height:0;overflow:auto;padding:10px;border:1px solid var(--line);border-radius:var(--r-card);background:var(--surface)}
.rail-title{display:flex;align-items:center;gap:7px;padding:3px 10px 9px;color:var(--g-ink);font-size:10.5px;font-weight:750;letter-spacing:.11em;text-transform:uppercase}
.rail-title .icon{width:14px;height:14px;stroke-width:2.1}
.rail-list{display:grid;gap:2px}
.rail-link{display:flex;align-items:center;gap:10px;min-width:0;padding:6px 12px 6px 7px;border-radius:var(--r-pill);color:var(--text);font-size:12.5px;font-weight:550;text-decoration:none;white-space:nowrap}
.rail-link .badge{width:28px;height:28px;background:color-mix(in srgb,var(--g1) 15%,transparent);color:var(--g-ink)}
.rail-link .badge .icon{width:16px;height:16px}
.rail-link[aria-current="true"]{background:color-mix(in srgb,var(--g1) 13%,transparent);font-weight:700}
.rail-link[aria-current="true"] .badge{background:var(--g1);color:var(--on-g)}
.workspace{min-width:0}
.workspace-card{overflow:hidden;border:1px solid var(--line);border-radius:var(--r-card);background:var(--surface);box-shadow:var(--shadow)}
.workspace-header{display:flex;align-items:center;gap:18px;padding:26px 30px;border-bottom:1px solid var(--line);background:color-mix(in srgb,var(--g1) 6%,var(--surface))}
.workspace-header .badge{width:60px;height:60px;box-shadow:var(--shadow)}
.workspace-header .badge .icon{width:30px;height:30px}
.workspace-header h1{font:600 clamp(23px,3vw,30px)/1.2 var(--display);letter-spacing:-.02em}
#toolTitle:focus{outline:none}
.workspace-body{padding:26px 30px 30px}
.dropzone{padding:44px 20px 32px;border:2px dashed color-mix(in srgb,var(--g1) 55%,var(--line-strong));border-radius:var(--r-card);background:color-mix(in srgb,var(--g1) 4%,transparent);text-align:center;cursor:pointer;transition:border-color 180ms ease,background-color 180ms ease,transform 180ms var(--ease-out)}
.dropzone.over{border-style:solid;border-color:var(--accent);background:color-mix(in srgb,var(--g1) 15%,transparent);transform:scale(1.006)}
.drop-icon{display:grid;place-items:center;width:62px;height:62px;margin:0 auto 14px;border-radius:50%;background:var(--pine);color:var(--mint);box-shadow:0 10px 22px rgba(14,43,34,.22)}
.drop-icon .icon{width:28px;height:28px;stroke-width:2}
.dropzone h2{margin-bottom:14px;font:600 18px/1.3 var(--display)}
.drop-formats{display:flex;flex-wrap:wrap;justify-content:center;gap:5px;margin-top:16px}
.drop-formats span{padding:2px 10px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface);color:var(--muted);font:10px/1.6 var(--mono)}
.primary,.secondary,.quiet{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:42px;padding:10px 20px;border:1px solid transparent;border-radius:var(--r-pill);font-size:13px;font-weight:650;text-decoration:none}
.primary{background:var(--primary);color:var(--primary-text);box-shadow:var(--shadow);overflow-wrap:anywhere}
.secondary{border-color:var(--line-strong);background:var(--surface);color:var(--text)}
.quiet{background:transparent;color:var(--text)}
.primary .icon,.secondary .icon,.quiet .icon{width:17px;height:17px}
.file-list{display:grid;gap:8px;margin-top:14px}
.file-row{display:grid;grid-template-columns:36px minmax(0,1fr) auto;align-items:center;gap:11px;padding:8px 14px 8px 10px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface-2)}
.file-row .badge{width:36px;height:36px}
.file-row .badge .icon{width:18px;height:18px}
.file-name{overflow:hidden;font:500 12.5px/1.4 var(--mono);white-space:nowrap;text-overflow:ellipsis}
.file-meta{margin-top:2px;color:var(--muted);font:10.5px/1.4 var(--mono)}
.file-actions{display:flex;gap:3px}
.tool-options{display:flex;flex-wrap:wrap;align-items:end;gap:14px;margin-top:16px;padding:16px;border:1px solid var(--line);border-radius:var(--r-panel);background:var(--surface-2)}
.field{display:grid;gap:6px;flex:1 1 180px;max-width:300px}
.field label{color:var(--muted);font-size:11px;font-weight:650}
.field input,.field select{width:100%;min-height:40px;padding:9px 14px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface);color:var(--text)}
.field input::placeholder{color:var(--muted)}
.field-help{width:100%;color:var(--muted);font-size:11px}
.action-row{display:flex;align-items:center;flex-wrap:wrap;gap:10px;margin-top:20px}
.selection-hint{color:var(--muted);font-size:11.5px}
.status{display:flex;align-items:center;gap:9px;margin-top:16px;padding:12px 16px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface-2);color:var(--muted);font-size:12.5px}
.status-icon{display:grid;place-items:center;flex:none}
.status-icon .icon{width:17px;height:17px}
.status.error{border-color:color-mix(in srgb,var(--danger) 25%,transparent);background:var(--danger-soft);color:var(--danger)}
.status.success{border-color:color-mix(in srgb,var(--success) 24%,transparent);background:var(--success-soft);color:var(--success)}
.progress-card{margin-top:18px;padding:16px 18px;border:1px solid var(--line);border-radius:var(--r-panel);background:var(--surface-2)}
.progress-heading{display:flex;align-items:center;gap:8px;font-size:12.5px;font-weight:620}
.progress-heading .icon{width:16px;height:16px}
.results{margin-bottom:22px;padding:18px 20px;border:1px solid var(--line);border-radius:var(--r-card);background:var(--surface);box-shadow:var(--shadow)}
.results h2{display:flex;align-items:center;gap:9px;font:600 17px/1.3 var(--display)}
.results h2 .icon{width:19px;height:19px;color:var(--accent-ink)}
.result-row{grid-template-columns:minmax(0,1fr) auto}
.result-row .file-actions{align-items:center;gap:6px}
.result-row .secondary{min-height:34px;padding:6px 12px}
.progress-bar.measured{animation:none;transition:width 400ms linear}
.progress-track{height:6px;margin-top:12px;overflow:hidden;border-radius:999px;background:color-mix(in srgb,var(--text) 8%,transparent)}
.progress-bar{width:34%;height:100%;border-radius:inherit;background:var(--accent-ink);animation:indeterminate 1.15s linear infinite}
@keyframes indeterminate{from{transform:translateX(-110%)}to{transform:translateX(310%)}}
.result-card{margin-top:26px;padding-top:24px;border-top:1px solid var(--line)}
.result-top{display:flex;align-items:center;gap:13px}
.success-icon{display:grid;place-items:center;flex:none;width:44px;height:44px;border-radius:50%;background:var(--success-soft);color:var(--success)}
.success-icon .icon{width:22px;height:22px}
.result-top h2{font:600 18px/1.3 var(--display)}
.result-top p{margin-top:3px;color:var(--muted);font-size:12px}
.result-actions{display:flex;align-items:center;flex-wrap:wrap;gap:9px;margin-top:17px}
.note{margin-top:14px;padding:12px 16px;border-radius:16px;background:var(--accent-soft);color:var(--muted);font-size:12px;line-height:1.55}
.note ul{margin:6px 0 0;padding-left:18px}
.table-preview-head{display:flex;align-items:center;justify-content:space-between;gap:12px;margin:22px 0 9px;color:var(--muted);font-size:11px}
.table-preview-head strong{display:flex;align-items:center;gap:7px;color:var(--text);font-size:12px;font-weight:650}
.table-preview-head strong .icon{width:15px;height:15px;color:var(--accent-ink)}
.wrap{overflow:auto;max-height:440px;border:1px solid var(--line);border-radius:var(--r-panel);background:var(--surface)}
table{border-collapse:separate;border-spacing:0;width:100%;min-width:520px;font-size:12px}
th,td{min-width:96px;padding:9px 11px;border-right:1px solid var(--line);border-bottom:1px solid var(--line);vertical-align:top;background:var(--surface)}
th:first-child,td:first-child{position:sticky;left:0;z-index:2;min-width:34px;width:34px;text-align:center}
th{position:sticky;top:0;z-index:3;background:color-mix(in srgb,var(--g-ink) 12%,var(--surface));font-weight:650;text-align:left}
th:first-child{z-index:4;background:color-mix(in srgb,var(--g-ink) 20%,var(--surface))}
tr:last-child td{border-bottom:0}th:last-child,td:last-child{border-right:0}
tr.dt td{position:sticky;top:37px;z-index:1;background:var(--surface-2);color:var(--muted);font-size:10px;text-align:center}
tr.dt td:first-child{z-index:2}
td[contenteditable]:focus,th[contenteditable]:focus{outline:2px solid var(--accent);outline-offset:-2px;background:var(--accent-soft)}
td.x{color:var(--muted);cursor:pointer}
.ai-controls{display:flex;align-items:center;flex-wrap:wrap;gap:8px;margin-left:auto}
.ai-controls select{min-height:38px;max-width:210px;padding:7px 14px;border:1px solid var(--line);border-radius:var(--r-pill);background:var(--surface);font-size:12px}
.ai-hint{color:var(--muted);font-size:10.5px}
.preview{display:block;max-width:100%;max-height:360px;margin-top:16px;border:1px solid var(--line);border-radius:var(--r-panel);background:var(--surface)}
.closed-card{display:grid;place-content:center;justify-items:center;min-height:100vh;padding:24px;text-align:center}
.closed-card h1{font:600 34px/1.2 var(--display)}.closed-card p{margin-top:10px;color:var(--muted)}

@media(hover:hover) and (pointer:fine){
  .tool-card:hover{border-color:color-mix(in srgb,var(--g1) 70%,transparent);box-shadow:var(--shadow-lift);transform:translateY(-2px)}
  .group-card:hover{border-color:var(--line-strong)}
  .back:hover,.secondary:hover{background:var(--surface-2);border-color:var(--line-strong)}
  .rail-link:hover{background:color-mix(in srgb,var(--text) 5%,transparent)}
  .icon-button:hover{background:color-mix(in srgb,var(--text) 7%,transparent);color:var(--text)}
  .icon-button.danger:hover{background:var(--danger-soft);color:var(--danger)}
  .primary:hover{filter:brightness(.95)}
  .quiet:hover{background:var(--accent-soft)}
}
@media(max-width:900px){
  .topbar-inner{grid-template-columns:minmax(0,1fr) auto;gap:10px 12px}
  .search{grid-column:1/-1;grid-row:2}
  .search kbd{display:none}
  .tool-view{grid-template-columns:minmax(0,1fr);gap:14px;padding-top:16px}
  .rail{position:static;max-height:none;min-width:0;gap:10px}
  .back{align-self:flex-start}
  .rail-box{padding:6px}
  .rail-title{display:none}
  .rail-list{display:flex;overflow-x:auto;gap:4px;padding:3px}
  .rail-link{flex:none}
}
@media(max-width:640px){
  .topbar{position:static}
  .topbar-inner{padding:10px 14px}
  .page{padding:0 14px 36px}
  .group-cards{grid-template-columns:repeat(6,minmax(0,1fr));gap:8px;margin-bottom:14px}
  .group-card{grid-column:span 2;padding:12px 4px 10px}
  .drop-hero{min-height:240px}
  .group-card:nth-child(n+4){grid-column:span 3}
  .group{padding:17px 13px;border-radius:20px}
  .tool-grid{grid-template-columns:repeat(auto-fill,minmax(88px,1fr));gap:8px}
  .tool-card{padding:12px 4px 10px;font-size:11.5px}
  .workspace-card{border-radius:20px}
  .workspace-header{gap:13px;padding:18px 16px}
  .workspace-header .badge{width:46px;height:46px}
  .workspace-header .badge .icon{width:23px;height:23px}
  .workspace-body{padding:16px}
  .dropzone{padding:30px 14px 24px}
  .action-row .primary,.action-row .secondary{flex:1}
  .selection-hint{width:100%}
  .ai-controls{width:100%;margin-left:0}
  .table-preview-head{flex-direction:column;align-items:flex-start;gap:3px}
}
@media(max-width:520px){
  .brand-svg{height:34px}
  .privacy-pill{justify-content:center;width:34px;padding:0}
  .privacy-pill span{display:none}
}
@media(max-width:420px){
  .topbar-actions{gap:6px}
  .theme-toggle,.quit-toggle,.privacy-pill{width:34px;height:34px}
}
@media(max-width:360px){
  .brand-svg{height:30px}
}
html.theme-changing,html.theme-changing *,html.theme-changing *::before,html.theme-changing *::after{
  transition-property:color,background-color,border-color,box-shadow,outline-color,fill,stroke,opacity,transform;
  transition-duration:var(--theme-duration);transition-timing-function:var(--ease-out)
}
@media(prefers-reduced-motion:reduce){
  *,*::before,*::after{scroll-behavior:auto!important;animation:none!important;transition-duration:.01ms!important}
  .progress-bar{width:100%;opacity:.55;transform:none}
  .tool-card:hover,.dropzone.over{transform:none}
}
@media(prefers-reduced-transparency:reduce){.topbar{background:var(--bg);backdrop-filter:none}}
@media(prefers-contrast:more){.group-card,.group,.tool-card,.workspace-card,.dropzone,.file-row,.status,.progress-card{border-color:var(--line-strong)}}
</style>
</head>
<body>
<svg class="svg-sprite" aria-hidden="true" xmlns="http://www.w3.org/2000/svg">
  <symbol id="i-search" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="m20 20-4-4"/></symbol>
  <symbol id="i-upload" viewBox="0 0 24 24"><path d="M12 16V4m-5 5 5-5 5 5M4 15v4a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-4"/></symbol>
  <symbol id="i-download" viewBox="0 0 24 24"><path d="M12 4v12m-5-5 5 5 5-5M4 19v1a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-1"/></symbol>
  <symbol id="i-lock" viewBox="0 0 24 24"><rect x="5" y="10" width="14" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3M12 14v3"/></symbol>
  <symbol id="i-moon" viewBox="0 0 24 24"><path d="M20.5 14.2A8.5 8.5 0 0 1 9.8 3.5 8.5 8.5 0 1 0 20.5 14.2Z"/></symbol>
  <symbol id="i-sun" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></symbol>
  <symbol id="i-power" viewBox="0 0 24 24"><path d="M12 2v10M5.6 5.6a9 9 0 1 0 12.8 0"/></symbol>
  <symbol id="i-check" viewBox="0 0 24 24"><path d="m5 12 4 4L19 6"/></symbol>
  <symbol id="i-x" viewBox="0 0 24 24"><path d="m6 6 12 12M18 6 6 18"/></symbol>
  <symbol id="i-back" viewBox="0 0 24 24"><path d="M19 12H5m5-5-5 5 5 5"/></symbol>
  <symbol id="i-up" viewBox="0 0 24 24"><path d="m6 14 6-6 6 6"/></symbol>
  <symbol id="i-down" viewBox="0 0 24 24"><path d="m6 10 6 6 6-6"/></symbol>
  <symbol id="i-spark" viewBox="0 0 24 24"><path d="m12 3 1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8ZM19 16l.8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8Z"/></symbol>
  <symbol id="i-file-out" viewBox="0 0 24 24"><path d="M13 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3M13 3v5h5M11 12h10m-3-3 3 3-3 3"/></symbol>
  <symbol id="i-file-plus" viewBox="0 0 24 24"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9Zv6h6M12 12v6M9 15h6"/></symbol>
  <symbol id="i-sliders" viewBox="0 0 24 24"><path d="M4 7h9M19 7h1M4 17h1M11 17h9"/><circle cx="16" cy="7" r="3"/><circle cx="8" cy="17" r="3"/></symbol>
  <symbol id="i-video" viewBox="0 0 24 24"><rect x="2" y="5" width="14" height="14" rx="3"/><path d="m16 10 6-3v10l-6-3"/></symbol>
  <symbol id="i-music" viewBox="0 0 24 24"><path d="M9 18V5l11-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="17" cy="16" r="3"/></symbol>
  <symbol id="i-film" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M8 3v18M16 3v18M3 8h5M3 16h5M16 8h5M16 16h5M8 12h8"/></symbol>
  <symbol id="i-mute" viewBox="0 0 24 24"><path d="M11 5 6 9H3v6h3l5 4ZM16 9l5 6M21 9l-5 6"/></symbol>
  <symbol id="i-resize" viewBox="0 0 24 24"><path d="M14 3h7v7M21 3l-8 8M10 21H3v-7M3 21l8-8"/></symbol>
  <symbol id="i-eraser" viewBox="0 0 24 24"><path d="m4 15 9-10 7 7-8 8H8ZM8 11l7 7M11 20h10"/></symbol>
  <symbol id="i-swap" viewBox="0 0 24 24"><path d="M4 8h15m-4-4 4 4-4 4M20 16H5m4-4-4 4 4 4"/></symbol>
  <symbol id="i-table" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M10 10v10"/></symbol>
  <symbol id="i-word" viewBox="0 0 24 24"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9Zv6h6M7.5 12l1.8 6 2.7-5 2.7 5 1.8-6"/></symbol>
  <symbol id="i-slides" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="13" rx="2"/><path d="M12 16v3M8 21l4-2 4 2M8 12V9M12 12V7M16 12v-2"/></symbol>
  <symbol id="i-image" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="m21 15-5-5L5 21"/></symbol>
  <symbol id="i-png" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><path d="M9 3v18M15 3v18M3 9h18M3 15h18" stroke-dasharray="2 3"/><circle cx="12" cy="12" r="3.5"/></symbol>
  <symbol id="i-tiff" viewBox="0 0 24 24"><rect x="7" y="7" width="14" height="14" rx="2"/><path d="M17 3H5a2 2 0 0 0-2 2v12M21 17l-4-4-8 8"/></symbol>
  <symbol id="i-bmp" viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/></symbol>
  <symbol id="i-text" viewBox="0 0 24 24"><path d="M5 6V4h14v2M12 4v16M9 20h6"/></symbol>
  <symbol id="i-csv" viewBox="0 0 24 24"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9Zv6h6M8 13h2M14 13h2M8 17h2M14 17h2"/></symbol>
  <symbol id="i-code" viewBox="0 0 24 24"><path d="m8 7-5 5 5 5M16 7l5 5-5 5M14 4l-4 16"/></symbol>
  <symbol id="i-markdown" viewBox="0 0 24 24"><rect x="2" y="5" width="20" height="14" rx="2"/><path d="M6 15V9l3 3 3-3v6M17 9v6m-2.5-2.5L17 15l2.5-2.5"/></symbol>
  <symbol id="i-json" viewBox="0 0 24 24"><path d="M9 4H8a2 2 0 0 0-2 2v4a2 2 0 0 1-2 2 2 2 0 0 1 2 2v4a2 2 0 0 0 2 2h1M15 4h1a2 2 0 0 1 2 2v4a2 2 0 0 0 2 2 2 2 0 0 0-2 2v4a2 2 0 0 1-2 2h-1"/></symbol>
  <symbol id="i-merge" viewBox="0 0 24 24"><path d="M5 3v4c0 5 7 5 7 10v4M19 3v4c0 5-7 5-7 10m-4-3 4 4 4-4" /></symbol>
  <symbol id="i-split" viewBox="0 0 24 24"><circle cx="6" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><path d="M20 4 8.5 15.5M14.5 14.5 20 20M8.5 8.5 12 12"/></symbol>
  <symbol id="i-compress" viewBox="0 0 24 24"><path d="M4 9h5V4M20 9h-5V4M4 15h5v5M20 15h-5v5"/></symbol>
  <symbol id="i-watermark" viewBox="0 0 24 24"><path d="M12 3s6 6.2 6 11a6 6 0 0 1-12 0c0-4.8 6-11 6-11ZM9 14a3 3 0 0 0 3 3"/></symbol>
  <symbol id="i-numbers" viewBox="0 0 24 24"><path d="M10 3 8 21M16 3l-2 18M4 9h17M3 15h17"/></symbol>
  <symbol id="i-extract" viewBox="0 0 24 24"><path d="M12 21H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h8l6 6v3M14 3v6h6M18 22v-7m-3 3 3-3 3 3"/></symbol>
  <symbol id="i-trash" viewBox="0 0 24 24"><path d="M4 7h16M9 7V4h6v3M6 7l1 13a2 2 0 0 0 2 1h6a2 2 0 0 0 2-1l1-13M10 11v6M14 11v6"/></symbol>
  <symbol id="i-reorder" viewBox="0 0 24 24"><path d="M7 20V5M3 9l4-4 4 4M17 4v15m-4-4 4 4 4-4"/></symbol>
  <symbol id="i-rotate" viewBox="0 0 24 24"><path d="M20 12a8 8 0 1 1-2.3-5.6L20 8.7M20 3v6h-6"/></symbol>
  <symbol id="i-folder" viewBox="0 0 24 24"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2Z"/></symbol>
  <symbol id="i-nib" viewBox="0 0 24 24"><path d="M12 2c-2.8 3.4-5 6.2-5 9.6a5 5 0 0 0 2.5 4.3V21l2.5-2 2.5 2v-5.1a5 5 0 0 0 2.5-4.3C17 8.2 14.8 5.4 12 2Z"/><circle cx="12" cy="11.6" r="1.5"/><path d="M12 13.1v3.4"/></symbol>
  <symbol id="i-info" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 7.6v.4"/></symbol>
  <symbol id="i-alert" viewBox="0 0 24 24"><path d="M12 3 2.5 20h19ZM12 10v4.5M12 17.4v.2"/></symbol>
</svg>
<header class="topbar">
  <div class="topbar-inner">
        <a class="brand" href="#" aria-label="Qilvestoir home">
      <span class="brand-mark" aria-hidden="true">
        <svg class="brand-svg brand-svg-light" viewBox="0 0 600 150" aria-hidden="true"><g transform="translate(22,15) scale(0.5)"><circle cx="120" cy="120" r="120" fill="#0E2B22"/><circle cx="120" cy="120" r="106" fill="none" stroke="#4FD6A0" stroke-width="3"/><g transform="translate(-2,8)"><circle cx="120" cy="112" r="52" fill="none" stroke="#F2F8F5" stroke-width="18"/><path d="M130.3 122.3 L151.5 123.7 L184 176 L131.7 143.5 Z" fill="#4FD6A0" stroke="#0E2B22" stroke-width="5" stroke-linejoin="round"/><line x1="151" y1="143" x2="180" y2="172" stroke="#0E2B22" stroke-width="2.5"/><circle cx="151" cy="143" r="4.5" fill="#0E2B22"/></g></g><g fill="#0E2B22"><path transform="translate(175.0,93) scale(0.05,-0.05)" d="M573 -215Q510 -215 463.5 -199.5Q417 -184 391.0 -143.5Q365 -103 365 -29V-15Q308 -7 261 16Q189 51 141.5 107.5Q94 164 70.5 229.5Q47 295 47 356V378Q47 445 71.0 511.5Q95 578 143.5 632.0Q192 686 264.0 718.5Q336 751 433 751Q529 751 601.0 718.5Q673 686 721.5 632.0Q770 578 794.0 511.5Q818 445 818 378V356Q818 295 794.5 229.5Q771 164 723.5 107.5Q676 51 604 16Q556 -7 497 -15V-38Q497 -69 514.5 -85.5Q532 -102 562 -102H676V-215ZM433 113Q489 113 533.5 133.0Q578 153 609.5 188.5Q641 224 657.5 269.5Q674 315 674 366Q674 421 657.5 467.0Q641 513 609.5 547.0Q578 581 533.0 600.0Q488 619 433 619Q377 619 332.0 600.0Q287 581 255.5 547.0Q224 513 207.5 467.0Q191 421 191 366Q191 315 207.5 269.5Q224 224 255.5 188.5Q287 153 332.0 133.0Q377 113 433 113Z"/><path transform="translate(225.2,93) scale(0.05,-0.05)" d="M92 0V730H234V0Z"/><path transform="translate(248.6,93) scale(0.05,-0.05)" d="M90 0V730H232V125H527V0Z"/><path transform="translate(283.2,93) scale(0.05,-0.05)" d="M254 0 21 730H168L354 118H389L562 730H704L488 0Z"/><path transform="translate(326.6,93) scale(0.05,-0.05)" d="M90 0V730H532V610H229V431H514V311H229V120H540V0Z"/><path transform="translate(363.4,93) scale(0.05,-0.05)" d="M339 -19Q242 -19 175.5 12.0Q109 43 74.0 97.5Q39 152 39 221H178Q178 192 194.0 164.5Q210 137 245.5 120.0Q281 103 339 103Q391 103 426.0 118.0Q461 133 478.0 157.5Q495 182 495 213Q495 252 462.0 275.5Q429 299 360 305L296 310Q191 319 128.5 375.5Q66 432 66 525Q66 595 99.0 645.5Q132 696 191.5 723.5Q251 751 331 751Q414 751 474.0 722.0Q534 693 567.0 640.5Q600 588 600 517H461Q461 547 446.5 572.5Q432 598 403.5 613.5Q375 629 331 629Q289 629 261.0 615.0Q233 601 219.0 577.0Q205 553 205 525Q205 491 230.0 465.5Q255 440 309 436L373 430Q451 424 510.0 397.0Q569 370 601.5 324.0Q634 278 634 213Q634 144 598.0 91.5Q562 39 495.5 10.0Q429 -19 339 -19Z"/><path transform="translate(404.1,93) scale(0.05,-0.05)" d="M234 0V605H23V730H587V605H376V0Z"/><path transform="translate(441.6,93) scale(0.05,-0.05)" d="M433 -19Q334 -19 261.5 16.0Q189 51 141.5 107.5Q94 164 70.5 229.5Q47 295 47 356V378Q47 445 71.0 511.5Q95 578 143.5 632.0Q192 686 264.0 718.5Q336 751 433 751Q529 751 601.0 718.5Q673 686 721.5 632.0Q770 578 794.0 511.5Q818 445 818 378V356Q818 295 794.5 229.5Q771 164 723.5 107.5Q676 51 603.5 16.0Q531 -19 433 -19ZM433 113Q489 113 533.5 133.0Q578 153 609.5 188.5Q641 224 657.5 269.5Q674 315 674 366Q674 421 657.5 467.0Q641 513 609.5 547.0Q578 581 533.0 600.0Q488 619 433 619Q377 619 332.0 600.0Q287 581 255.5 547.0Q224 513 207.5 467.0Q191 421 191 366Q191 315 207.5 269.5Q224 224 255.5 188.5Q287 153 332.0 133.0Q377 113 433 113Z"/><path transform="translate(491.9,93) scale(0.05,-0.05)" d="M92 0V730H234V0Z"/><path transform="translate(515.2,93) scale(0.05,-0.05)" d="M90 0V735H361Q449 735 513.5 709.0Q578 683 613.0 630.0Q648 577 648 497V481Q648 400 612.5 348.0Q577 296 513 270Q510 269 507 268L702 0H536L364 244Q362 244 361 244H232V0ZM232 614V359H376Q415 359 443.5 375.0Q472 391 488.0 420.0Q504 449 504 486Q504 524 488.0 553.0Q472 582 443.5 598.0Q415 614 376 614Z"/></g></svg>
        <svg class="brand-svg brand-svg-dark" viewBox="0 0 600 150" aria-hidden="true"><g transform="translate(22,15) scale(0.5)"><circle cx="120" cy="120" r="120" fill="#4FD6A0"/><circle cx="120" cy="120" r="106" fill="none" stroke="#0E2B22" stroke-width="3"/><g transform="translate(-2,8)"><circle cx="120" cy="112" r="52" fill="none" stroke="#0E2B22" stroke-width="18"/><path d="M130.3 122.3 L151.5 123.7 L184 176 L131.7 143.5 Z" fill="#0E2B22" stroke="#4FD6A0" stroke-width="5" stroke-linejoin="round"/><line x1="151" y1="143" x2="180" y2="172" stroke="#4FD6A0" stroke-width="2.5"/><circle cx="151" cy="143" r="4.5" fill="#4FD6A0"/></g></g><g fill="#F2F8F5"><path transform="translate(175.0,93) scale(0.05,-0.05)" d="M573 -215Q510 -215 463.5 -199.5Q417 -184 391.0 -143.5Q365 -103 365 -29V-15Q308 -7 261 16Q189 51 141.5 107.5Q94 164 70.5 229.5Q47 295 47 356V378Q47 445 71.0 511.5Q95 578 143.5 632.0Q192 686 264.0 718.5Q336 751 433 751Q529 751 601.0 718.5Q673 686 721.5 632.0Q770 578 794.0 511.5Q818 445 818 378V356Q818 295 794.5 229.5Q771 164 723.5 107.5Q676 51 604 16Q556 -7 497 -15V-38Q497 -69 514.5 -85.5Q532 -102 562 -102H676V-215ZM433 113Q489 113 533.5 133.0Q578 153 609.5 188.5Q641 224 657.5 269.5Q674 315 674 366Q674 421 657.5 467.0Q641 513 609.5 547.0Q578 581 533.0 600.0Q488 619 433 619Q377 619 332.0 600.0Q287 581 255.5 547.0Q224 513 207.5 467.0Q191 421 191 366Q191 315 207.5 269.5Q224 224 255.5 188.5Q287 153 332.0 133.0Q377 113 433 113Z"/><path transform="translate(225.2,93) scale(0.05,-0.05)" d="M92 0V730H234V0Z"/><path transform="translate(248.6,93) scale(0.05,-0.05)" d="M90 0V730H232V125H527V0Z"/><path transform="translate(283.2,93) scale(0.05,-0.05)" d="M254 0 21 730H168L354 118H389L562 730H704L488 0Z"/><path transform="translate(326.6,93) scale(0.05,-0.05)" d="M90 0V730H532V610H229V431H514V311H229V120H540V0Z"/><path transform="translate(363.4,93) scale(0.05,-0.05)" d="M339 -19Q242 -19 175.5 12.0Q109 43 74.0 97.5Q39 152 39 221H178Q178 192 194.0 164.5Q210 137 245.5 120.0Q281 103 339 103Q391 103 426.0 118.0Q461 133 478.0 157.5Q495 182 495 213Q495 252 462.0 275.5Q429 299 360 305L296 310Q191 319 128.5 375.5Q66 432 66 525Q66 595 99.0 645.5Q132 696 191.5 723.5Q251 751 331 751Q414 751 474.0 722.0Q534 693 567.0 640.5Q600 588 600 517H461Q461 547 446.5 572.5Q432 598 403.5 613.5Q375 629 331 629Q289 629 261.0 615.0Q233 601 219.0 577.0Q205 553 205 525Q205 491 230.0 465.5Q255 440 309 436L373 430Q451 424 510.0 397.0Q569 370 601.5 324.0Q634 278 634 213Q634 144 598.0 91.5Q562 39 495.5 10.0Q429 -19 339 -19Z"/><path transform="translate(404.1,93) scale(0.05,-0.05)" d="M234 0V605H23V730H587V605H376V0Z"/><path transform="translate(441.6,93) scale(0.05,-0.05)" d="M433 -19Q334 -19 261.5 16.0Q189 51 141.5 107.5Q94 164 70.5 229.5Q47 295 47 356V378Q47 445 71.0 511.5Q95 578 143.5 632.0Q192 686 264.0 718.5Q336 751 433 751Q529 751 601.0 718.5Q673 686 721.5 632.0Q770 578 794.0 511.5Q818 445 818 378V356Q818 295 794.5 229.5Q771 164 723.5 107.5Q676 51 603.5 16.0Q531 -19 433 -19ZM433 113Q489 113 533.5 133.0Q578 153 609.5 188.5Q641 224 657.5 269.5Q674 315 674 366Q674 421 657.5 467.0Q641 513 609.5 547.0Q578 581 533.0 600.0Q488 619 433 619Q377 619 332.0 600.0Q287 581 255.5 547.0Q224 513 207.5 467.0Q191 421 191 366Q191 315 207.5 269.5Q224 224 255.5 188.5Q287 153 332.0 133.0Q377 113 433 113Z"/><path transform="translate(491.9,93) scale(0.05,-0.05)" d="M92 0V730H234V0Z"/><path transform="translate(515.2,93) scale(0.05,-0.05)" d="M90 0V735H361Q449 735 513.5 709.0Q578 683 613.0 630.0Q648 577 648 497V481Q648 400 612.5 348.0Q577 296 513 270Q510 269 507 268L702 0H536L364 244Q362 244 361 244H232V0ZM232 614V359H376Q415 359 443.5 375.0Q472 391 488.0 420.0Q504 449 504 486Q504 524 488.0 553.0Q472 582 443.5 598.0Q415 614 376 614Z"/></g></svg>
      </span>
    </a>
    <div class="search">
      <svg class="icon" aria-hidden="true"><use href="#i-search"></use></svg>
      <input class="tool-search" id="toolSearch" type="search" placeholder="Search tools" aria-label="Find a conversion tool" autocomplete="off">
      <kbd aria-hidden="true">/</kbd>
    </div>
    <div class="topbar-actions">
      <div class="privacy-pill" role="note" aria-label="Local only: files are transcribed on this device, never uploaded; fair copies are deleted after two days" title="Local only - no upload"><svg class="icon" aria-hidden="true"><use href="#i-lock"></use></svg><span>Local only - no upload</span></div>
      <button type="button" class="icon-button theme-toggle" id="themeToggle" aria-label="Switch to dark mode" title="Switch to dark mode"><svg class="icon moon" aria-hidden="true"><use href="#i-moon"></use></svg><svg class="icon sun" aria-hidden="true"><use href="#i-sun"></use></svg></button>
      <button type="button" class="icon-button quit-toggle" id="quitButton" aria-label="Quit Qilvestoir" title="Quit Qilvestoir"><svg class="icon" aria-hidden="true"><use href="#i-power"></use></svg></button>
    </div>
  </div>
</header>
<div class="page">
  <main id="home">
    <h1 class="visually-hidden">Qilvestoir tools</h1>
    <section class="results" id="results" aria-labelledby="resultsTitle" hidden>
      <h2 id="resultsTitle"><svg class="icon" aria-hidden="true"><use href="#i-file-out"></use></svg>Fair copies</h2>
      <div class="file-list" id="resultList"></div>
    </section>
    <section class="drop-hero" id="homeDrop" data-group="any" aria-labelledby="homeDropTitle">
      <div class="drop-icon" aria-hidden="true"><svg class="icon"><use href="#i-upload"></use></svg></div>
      <h2 id="homeDropTitle">Lay your document on the desk</h2>
      <button type="button" class="secondary hero-choose" id="homeChoose"><svg class="icon" aria-hidden="true"><use href="#i-folder"></use></svg>Choose files</button>
      <input id="homeInput" type="file" multiple hidden>
    </section>
    <div class="group-cards" id="groupCards" role="group" aria-label="Tool groups"></div>
    <nav class="groups" id="toolNav" aria-label="Conversion tools"></nav>
    <p class="empty" id="noResults" role="status" hidden><svg class="icon" aria-hidden="true"><use href="#i-search"></use></svg>No tool matches that search.</p>
  </main>
  <div class="tool-view" id="toolView" hidden>
    <aside class="rail">
      <a class="back" href="#"><svg class="icon" aria-hidden="true"><use href="#i-back"></use></svg>All tools</a>
      <div class="rail-box"><div class="rail-title" id="railTitle"></div><nav class="rail-list" id="railList" aria-label="Tools in this group"></nav></div>
    </aside>
    <main class="workspace" id="workspace">
      <section class="workspace-card" aria-labelledby="toolTitle">
        <header class="workspace-header">
          <div class="badge" id="headerIcon" aria-hidden="true"></div>
          <h1 id="toolTitle" tabindex="-1"></h1>
        </header>
        <div class="workspace-body">
          <div class="size-choice" id="modeTabs" role="group" aria-label="Turn into" hidden></div>
          <div class="dropzone" id="dropzone">
            <div class="drop-icon" aria-hidden="true"><svg class="icon"><use href="#i-upload"></use></svg></div>
            <h2 id="dropTitle"></h2>
            <button type="button" class="secondary" id="chooseFiles"><svg class="icon" aria-hidden="true"><use href="#i-folder"></use></svg><span>Choose files</span></button>
            <div class="drop-formats" id="dropFormats"></div>
          </div>
          <input id="fileInput" type="file" hidden>
          <div class="file-list" id="fileList" hidden></div>
          <div class="tool-options" id="toolOptions" hidden></div>
          <div class="action-row">
            <button type="button" class="primary" id="runButton" disabled><svg class="icon" aria-hidden="true"><use href="#i-nib"></use></svg><span>Convert</span></button>
            <button type="button" class="secondary" id="cancelButton" hidden><svg class="icon" aria-hidden="true"><use href="#i-x"></use></svg>Cancel</button>
            <span class="selection-hint" id="selectionHint"></span>
          </div>
          <div class="status" id="status" role="status" aria-live="polite" hidden></div>
          <div class="progress-card" id="progress" hidden>
            <div class="progress-heading"><svg class="icon" aria-hidden="true"><use href="#i-nib"></use></svg><span id="progressLabel">Transcribing…</span></div>
            <div class="progress-track"><div class="progress-bar"></div></div>
          </div>
          <section class="result-card" id="tableResult" hidden aria-labelledby="tableResultTitle">
            <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="tableResultTitle">Done. Your copy is on the desk.</h2><p id="tableMeta"></p></div></div>
            <div class="note" id="tableNotes" hidden></div>
            <div class="result-actions">
              <button type="button" class="primary" id="downloadTable"><svg class="icon"><use href="#i-download"></use></svg>Download Excel</button>
              <button type="button" class="quiet" id="startOverTable"><svg class="icon" aria-hidden="true"><use href="#i-rotate"></use></svg>Start over</button>
              <div class="ai-controls"><select id="model" aria-label="Local Ollama model" hidden></select><button type="button" class="secondary" id="aiButton" hidden><svg class="icon"><use href="#i-spark"></use></svg>AI re-read</button><span class="ai-hint" id="aiHint"></span></div>
            </div>
            <div class="table-preview-head"><strong><svg class="icon" aria-hidden="true"><use href="#i-table"></use></svg>Editable preview</strong><span>Click to edit · × removes a row</span></div>
            <div class="wrap"><table id="tbl"></table></div>
          </section>
          <section class="result-card" id="fileResult" hidden aria-labelledby="fileResultTitle">
            <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="fileResultTitle">Done. Your copy is on the desk.</h2><p id="fileMeta"></p></div></div>
            <div class="note" id="fileNote" hidden></div>
            <img class="preview" id="preview" alt="Converted page preview" hidden>
            <div class="result-actions"><a class="primary" id="downloadFile" download><svg class="icon"><use href="#i-download"></use></svg><span id="downloadLabel">Download file</span></a><button type="button" class="quiet" id="startOverFile"><svg class="icon" aria-hidden="true"><use href="#i-file-plus"></use></svg>Transcribe another</button></div>
          </section>
          <section class="result-card" id="zipResult" hidden aria-labelledby="zipResultTitle">
            <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="zipResultTitle">Inside this ZIP</h2><p id="zipMeta"></p></div></div>
            <div class="file-list" id="zipList"></div>
          </section>
        </div>
      </section>
    </main>
  </div>
</div>
<script>
const $=selector=>document.querySelector(selector);
const themeToggle=$("#themeToggle");
let themeTimer;
function setTheme(theme,animate=true){
  const root=document.documentElement,duration=parseFloat(getComputedStyle(root).getPropertyValue("--theme-duration"))||0;
  clearTimeout(themeTimer);
  root.classList.toggle("theme-changing",animate&&!matchMedia("(prefers-reduced-motion: reduce)").matches);
  if(root.classList.contains("theme-changing"))themeTimer=setTimeout(()=>root.classList.remove("theme-changing"),duration);
  root.dataset.theme=theme;
  const dark=theme==="dark",label=dark?"Switch to light mode":"Switch to dark mode";
  themeToggle.setAttribute("aria-label",label);themeToggle.setAttribute("aria-pressed",String(dark));themeToggle.title=label;
  try{localStorage.setItem("qilvestoir-theme",theme)}catch(e){}
}
themeToggle.onclick=()=>setTheme(document.documentElement.dataset.theme==="dark"?"light":"dark");
setTheme(document.documentElement.dataset.theme||"light",false);
const GROUPS=[
  {id:"convert",label:"Convert",icon:"swap",ids:["anyAny","docx","anyPdf","imageConvert","videoConvert","audioConvert","dataConvert","subtitles","qrCode"]},
  {id:"edit",label:"Edit",icon:"sliders",ids:["split","extract","delete","reorder","rotate","pdfCrop","pageNumbers","imageResize","imageCrop","imageRotate","videoTrim","videoRotate","videoSpeed","videoMute","audioTrim","audioVolume"]},
  {id:"compress",label:"Compress",icon:"compress",ids:["compress","imageCompress","videoCompress","audioCompress","officeCompress","gifCompress","zipMake","zipOpen"]},
  {id:"combine",label:"Combine",icon:"merge",ids:["merge","joinImages","picturesGif","videoJoin","audioJoin"]},
  {id:"protect",label:"Protect",icon:"lock",ids:["lock","unlock","watermark","imageStrip"]}
];
const VIDEO_TYPES=".mp4,.mov,.mkv,.webm,.avi,.m4v,.mpg,.mpeg,.wmv,.flv,.3gp";
const AUDIO_TYPES=".mp3,.m4a,.wav,.ogg,.opus,.flac,.aac,.wma,.aiff,.amr";
const MAX_UPLOAD=__MAX_UPLOAD_BYTES__,MAX_MEDIA=__MAX_MEDIA_BYTES__;
const gbLabel=bytes=>`${+(bytes/1073741824).toFixed(3)} GB`;
const isMedia=tool=>/^\/api\/(video|audio)-/.test(tool.endpoint||"");
const PICTURE_TYPES=".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif";
const PICTURE_NAMES="PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP";
const OFFICE_TYPES=".pptx,.ppt,.doc,.xls,.odt,.ods,.odp,.rtf";
const TOOLS={
  anyAny:{group:"convert",name:"Any file",title:"Convert any file",icon:"swap",accept:"",formats:"Documents, pictures, video, audio, e-books, data",drop:"Lay your document on the desk",multiple:true,minFiles:1,ordered:true,description:"Drop files, then pick what to turn them into.",action:"Convert",choices:list=>anyChoices(list)},
  docx:{group:"convert",name:"PDF to Word",title:"PDF to Word",icon:"word",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Create an editable Word document.",action:"Convert to Word"},
  xlsx:{group:"convert",name:"PDF to Excel",title:"PDF to Excel",icon:"table",accept:".pdf,.png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff",formats:"PDF, PNG, JPG, WEBP, BMP, TIFF",drop:"Lay your PDF or image on the desk",description:"Extract tables into editable Excel.",action:"Extract table"},
  pptx:{group:"convert",name:"PDF to PowerPoint",title:"PDF to PowerPoint",icon:"slides",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"One widescreen slide per page.",action:"Convert to PowerPoint"},
  pdfImage:{group:"convert",name:"PDF to image",title:"PDF to Image",icon:"image",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",keywords:"jpg jpeg png tiff bmp pictures",description:"Save pages as JPG, PNG, TIFF or BMP, or pull out the pictures inside.",action:"Convert",choices:()=>PDF_IMAGE_CHOICES},
  pdfText:{group:"convert",name:"PDF to text",title:"PDF to Text",icon:"text",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",keywords:"txt markdown html csv json",description:"Save as Text, Markdown, HTML, CSV or JSON.",action:"Convert",choices:()=>PDF_TEXT_CHOICES},
  anyPdf:{group:"convert",name:"Any to PDF",title:"Any to PDF",icon:"file-plus",accept:".docx,.xlsx,.csv,.txt,.text,.json,.md,.markdown,.html,.htm,.epub,"+OFFICE_TYPES+","+PICTURE_TYPES,formats:"Word, Excel, PowerPoint, Pictures, Text, HTML, EPUB",drop:"Lay your files on the desk",keywords:"word to pdf excel to pdf powerpoint to pdf image to pdf docx xlsx pptx jpg png",description:"Make one PDF from documents and pictures.",action:"Create PDF",endpoint:"api/any-to-pdf",send:"form",multiple:true,minFiles:1,ordered:true},
  imageExcel:{group:"convert",name:"Image to Excel",title:"Image to Excel",icon:"table",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff",formats:"PNG, JPG, WEBP, BMP, TIFF",drop:"Lay your image on the desk",keywords:"table ocr photo",description:"Read a table in a picture into Excel.",action:"Extract table"},
  imageConvert:{group:"convert",name:"Convert image",title:"Convert Image Formats",icon:"swap",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Lay your images on the desk",description:"Convert one or many images to a new format.",action:"Convert images",multiple:true,minFiles:1,options:"image"},
  videoConvert:{group:"convert",name:"Convert video",title:"Convert Video",icon:"video",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Convert to MP4, WebM, MOV or MKV.",action:"Convert video",endpoint:"api/video-convert",options:"videoFormat"},
  videoGif:{group:"convert",name:"Video to GIF",title:"Video to GIF",icon:"film",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Turn a short clip into an animated GIF.",action:"Make GIF",endpoint:"api/video-gif",options:"gif"},
  videoFrames:{group:"convert",name:"Video to pictures",title:"Video to Pictures",icon:"image",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Save a picture every few seconds.",action:"Save pictures",endpoint:"api/video-frames",fields:[{header:"X-Every",label:"One picture every",options:[["1","1 second"],["5","5 seconds"],["10","10 seconds"],["30","30 seconds"],["60","1 minute"]],value:"5"}]},
  extractAudio:{group:"convert",name:"Video to audio",title:"Video to Audio",icon:"music",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Save the sound of a video.",action:"Extract audio",endpoint:"api/audio-convert",options:"audioFormat"},
  audioConvert:{group:"convert",name:"Audio to Any",title:"Audio to Any",icon:"music",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Lay your audio on the desk",description:"Convert to MP3, M4A, WAV, OGG or FLAC.",action:"Convert audio",endpoint:"api/audio-convert",options:"audioFormat"},
  dataConvert:{group:"convert",name:"Data to Any",title:"Data to Any",icon:"table",accept:".csv,.tsv,.xlsx,.json,.xml",formats:"CSV, TSV, XLSX, JSON, XML",drop:"Lay your data file on the desk",keywords:"excel spreadsheet",description:"Switch between CSV, Excel, JSON, XML and TSV.",action:"Convert",choices:list=>DATA_CHOICES[fileKind(list[0].name)]},
  subtitles:{group:"convert",name:"Subtitles to Any",title:"Subtitles to Any",icon:"text",accept:".srt,.vtt",formats:"SRT, VTT",drop:"Lay your subtitle file on the desk",description:"SRT to VTT, or VTT to SRT.",action:"Convert",endpoint:"api/subtitles",send:"form"},
  qrCode:{group:"convert",name:"Text to QR",title:"Text to QR",icon:"bmp",accept:"",formats:"Link, Text",noFile:true,description:"Turn a link or text into a QR code.",action:"Make QR code",endpoint:"api/qr",fields:[{header:"",id:"qrText",label:"Link or text",value:"",placeholder:"https://example.com"},{header:"X-Format",label:"Save as",options:[["png","PNG"],["svg","SVG"]]}]},
  split:{group:"edit",name:"Split PDF",title:"Split PDF Pages",icon:"split",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Save each page as a separate PDF in one ZIP.",action:"Split PDF"},
  extract:{group:"edit",name:"Extract pages",title:"Extract PDF Pages",icon:"extract",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Keep only the pages you choose.",action:"Extract pages",options:"pages"},
  delete:{group:"edit",name:"Delete pages",title:"Delete PDF Pages",icon:"trash",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Remove selected pages and keep the rest.",action:"Delete pages",options:"pages"},
  reorder:{group:"edit",name:"Reorder pages",title:"Reorder PDF Pages",icon:"reorder",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Arrange every page in a new order.",action:"Reorder pages",options:"reorder"},
  rotate:{group:"edit",name:"Rotate pages",title:"Rotate PDF Pages",icon:"rotate",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Turn every page clockwise.",action:"Rotate PDF",options:"rotation"},
  pdfCrop:{group:"edit",name:"Crop PDF",title:"Crop PDF Pages",icon:"resize",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Cut the edges off every page.",action:"Crop PDF",endpoint:"api/crop-pdf",send:"form",fields:["Left","Top","Right","Bottom"].map(side=>({header:`X-${side}`,label:`Cut from ${side.toLowerCase()} (%)`,value:"",placeholder:"0"}))},
  pageNumbers:{group:"edit",name:"Page numbers",title:"Add Page Numbers",icon:"numbers",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Place page numbers in the footer of every page.",action:"Add page numbers",options:"pageNumbers"},
  imageResize:{group:"edit",name:"Resize image",title:"Resize Images",icon:"resize",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Lay your images on the desk",multiple:true,minFiles:1,description:"Shrink pictures to fit a size.",action:"Resize",endpoint:"api/image-resize",options:"resize"},
  imageCrop:{group:"edit",name:"Crop image",title:"Crop Images",icon:"resize",accept:PICTURE_TYPES,formats:PICTURE_NAMES,drop:"Lay your images on the desk",multiple:true,minFiles:1,description:"Cut the edges off pictures.",action:"Crop",endpoint:"api/image-crop",fields:["Left","Top","Right","Bottom"].map(side=>({header:`X-${side}`,label:`Cut from ${side.toLowerCase()} (%)`,value:"",placeholder:"0"}))},
  imageRotate:{group:"edit",name:"Rotate image",title:"Rotate or Flip Images",icon:"rotate",accept:PICTURE_TYPES,formats:PICTURE_NAMES,drop:"Lay your images on the desk",multiple:true,minFiles:1,keywords:"flip mirror",description:"Turn or mirror pictures.",action:"Rotate",endpoint:"api/image-rotate",fields:[{header:"X-Turn",label:"Turn",options:[["90","Right 90°"],["270","Left 90°"],["180","Upside down"],["flip-h","Mirror sideways"],["flip-v","Mirror up and down"]]}]},
  videoTrim:{group:"edit",name:"Trim video",title:"Trim Video",icon:"split",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Keep one part of a video.",action:"Trim video",endpoint:"api/video-trim",options:"trim"},
  videoRotate:{group:"edit",name:"Rotate video",title:"Rotate or Flip Video",icon:"rotate",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",keywords:"flip mirror",description:"Turn or mirror a video.",action:"Rotate video",endpoint:"api/video-rotate",fields:[{header:"X-Turn",label:"Turn",options:[["90","Right 90°"],["270","Left 90°"],["180","Upside down"],["flip-h","Mirror sideways"],["flip-v","Mirror up and down"]]}]},
  videoSpeed:{group:"edit",name:"Video speed",title:"Change Video Speed",icon:"film",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",keywords:"slow fast",description:"Make a video slower or faster.",action:"Change speed",endpoint:"api/video-speed",fields:[{header:"X-Speed",label:"Speed",options:[["0.5","0.5×"],["0.75","0.75×"],["1.25","1.25×"],["1.5","1.5×"],["2","2×"],["4","4×"]],value:"2"}]},
  videoMute:{group:"edit",name:"Mute video",title:"Remove Video Sound",icon:"mute",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Remove the sound without re-encoding.",action:"Remove sound",endpoint:"api/video-mute"},
  audioTrim:{group:"edit",name:"Trim audio",title:"Trim Audio",icon:"split",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Lay your audio on the desk",description:"Keep one part of a recording.",action:"Trim audio",endpoint:"api/audio-trim",options:"trim"},
  audioVolume:{group:"edit",name:"Change volume",title:"Change Audio Volume",icon:"music",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Lay your audio on the desk",keywords:"loudness louder quieter normalize",description:"Make audio louder or quieter, or even it out.",action:"Change volume",endpoint:"api/audio-volume",fields:[{header:"X-Change",label:"Volume",options:[["loudness","Even out loudness"],["5","Louder"],["10","Much louder"],["-5","Quieter"],["-10","Much quieter"]]}]},
  compress:{group:"compress",name:"Compress PDF",title:"Compress PDF",icon:"compress",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Shrink pictures and remove duplicate data.",action:"Compress PDF",options:"compress",targets:[1,5,10]},
  imageCompress:{group:"compress",name:"Compress image",title:"Compress Images",icon:"compress",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Lay your images on the desk",multiple:true,minFiles:1,description:"Make picture files smaller.",action:"Compress",endpoint:"api/image-compress",options:"compress",targets:[0.5,1,2]},
  videoCompress:{group:"compress",name:"Compress video",title:"Compress Video",icon:"compress",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your video on the desk",description:"Make a smaller MP4.",action:"Compress video",endpoint:"api/video-compress",options:"compress",targets:[10,25,100]},
  audioCompress:{group:"compress",name:"Compress audio",title:"Compress Audio",icon:"music",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Lay your audio on the desk",description:"Make recordings smaller.",action:"Compress audio",endpoint:"api/audio-compress",options:"compress"},
  officeCompress:{group:"compress",name:"Compress Office",title:"Compress Word, PowerPoint or Excel",icon:"slides",accept:".docx,.pptx,.xlsx",formats:"DOCX, PPTX, XLSX",drop:"Lay your document on the desk",keywords:"word powerpoint excel",description:"Shrink the pictures inside. The file stays editable.",action:"Compress",endpoint:"api/office-compress",options:"compress",form:true},
  gifCompress:{group:"compress",name:"Compress GIF",title:"Compress GIF",icon:"film",accept:".gif",formats:"GIF",drop:"Lay your GIF on the desk",description:"Fewer colours, frames and pixels.",action:"Compress GIF",endpoint:"api/video-compress-gif",options:"compress"},
  zipMake:{group:"compress",name:"Make ZIP or 7z",title:"Make a ZIP or 7z",icon:"compress",accept:"",formats:"Any files",drop:"Lay your files on the desk",multiple:true,minFiles:1,keywords:"archive password",description:"Pack files together, with a password if you like.",action:"Make archive",endpoint:"api/zip",fields:[{header:"X-Format",label:"Type",options:[["zip","ZIP"],["7z","7z (often smaller)"]]},{header:"X-Password",label:"Password (optional)",type:"password",value:""}]},
  zipOpen:{group:"compress",name:"Open ZIP or 7z",title:"Open a ZIP or 7z",icon:"file-out",accept:".zip,.7z",formats:"ZIP, 7Z",drop:"Lay your ZIP or 7z on the desk",keywords:"unzip extract",description:"See and save the files inside. A plain ZIP stays in your browser.",action:"Open",local:true,fields:[{header:"X-Password",label:"Password (only if locked)",type:"password",value:""}]},
  merge:{group:"combine",name:"Merge PDF",title:"Merge PDFs",icon:"merge",accept:".pdf",formats:"PDF",drop:"Lay your PDFs on the desk",description:"Combine PDFs in your chosen order.",action:"Merge PDFs",multiple:true,minFiles:2,ordered:true},
  joinImages:{group:"combine",name:"Join pictures",title:"Join Pictures",icon:"merge",accept:PICTURE_TYPES,formats:PICTURE_NAMES,drop:"Lay your pictures on the desk",multiple:true,minFiles:2,ordered:true,keywords:"combine collage",description:"Put pictures together into one.",action:"Join pictures",endpoint:"api/image-join",fields:[{header:"X-Direction",label:"Place them",options:[["vertical","One under another"],["horizontal","Side by side"]]}]},
  picturesGif:{group:"combine",name:"Pictures to GIF",title:"Pictures to GIF",icon:"film",accept:PICTURE_TYPES,formats:PICTURE_NAMES,drop:"Lay your pictures on the desk",multiple:true,minFiles:2,ordered:true,keywords:"animation",description:"Make an animated GIF from pictures.",action:"Make GIF",endpoint:"api/pictures-to-gif",fields:[{header:"X-Seconds",label:"Seconds per picture",value:"0.5"}]},
  videoJoin:{group:"combine",name:"Join videos",title:"Join Videos",icon:"merge",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Lay your videos on the desk",multiple:true,minFiles:2,ordered:true,join:true,keywords:"merge combine",description:"Put clips one after another.",action:"Join videos",endpoint:"api/video-join"},
  audioJoin:{group:"combine",name:"Join audio",title:"Join Audio",icon:"merge",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Lay your recordings on the desk",multiple:true,minFiles:2,ordered:true,join:true,keywords:"merge combine",description:"Put recordings one after another.",action:"Join audio",endpoint:"api/audio-join",fields:[{header:"X-Format",label:"Save as",options:[["mp3","MP3"],["m4a","M4A"],["wav","WAV"],["ogg","OGG"],["flac","FLAC"]]}]},
  lock:{group:"protect",name:"Add password",title:"Add a PDF Password",icon:"lock",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",keywords:"protect encrypt",description:"Lock a PDF with a password.",action:"Lock PDF",endpoint:"api/lock-pdf",send:"form",fields:[{header:"X-Password",label:"New password",type:"password",value:""}]},
  unlock:{group:"protect",name:"Remove password",title:"Remove a PDF Password",icon:"lock",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",keywords:"unlock decrypt",description:"Unlock a PDF whose password you know.",action:"Unlock PDF",endpoint:"api/unlock-pdf",send:"form",fields:[{header:"X-Password",label:"Current password",type:"password",value:""}]},
  watermark:{group:"protect",name:"Add watermark",title:"Watermark PDF",icon:"watermark",accept:".pdf",formats:"PDF",drop:"Lay your PDF on the desk",description:"Add a diagonal text watermark to every page.",action:"Add watermark",options:"watermark"},
  imageStrip:{group:"protect",name:"Remove photo info",title:"Remove Photo Metadata",icon:"eraser",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Lay your images on the desk",multiple:true,minFiles:1,description:"Remove location and camera details.",action:"Remove metadata",endpoint:"api/image-strip"}
};
// One "X to Any" card for several tools; buttons on its page pick which one.
const FAMILIES=[
  {name:"PDF to Any",icon:"file-out",description:"Turn a PDF into Word, Excel, PowerPoint, pictures or text.",members:[["docx","Word"],["xlsx","Excel"],["pptx","PowerPoint"],["pdfImage","Image"],["pdfText","Text"]]},
  {name:"Image to Any",icon:"image",description:"Change a picture's format, or read its table into Excel.",members:[["imageConvert","Image"],["imageExcel","Excel"]]},
  {name:"Video to Any",icon:"video",description:"Turn a video into another format, a GIF, pictures or audio.",members:[["videoConvert","Video"],["videoGif","GIF"],["videoFrames","Pictures"],["extractAudio","Audio"]]}
];
FAMILIES.forEach(family=>{
  const tools=family.members.map(([id])=>TOOLS[id]);
  const keywords=tools.map(tool=>`${tool.name} ${tool.title} ${tool.formats} ${tool.keywords||""} ${tool.description}`).join(" ");
  tools.forEach(tool=>{tool.family=family;tool.title=family.name});
  Object.assign(tools[0],{name:family.name,cardIcon:family.icon,cardDescription:family.description,keywords});
});
// the card that stands for a tool: itself, or the first of its family
const cardOf=id=>TOOLS[id].family?TOOLS[id].family.members[0][0]:id;
const nav=$("#toolNav"),fileInput=$("#fileInput"),dropzone=$("#dropzone"),search=$("#toolSearch");
let currentTool=null,files=[],controller=null,busy=false,outUrl=null,tableSource="table",tableFile=null,operationId=0,openGroup="",homeScroll=0;
const icon=name=>`<svg class="icon" aria-hidden="true"><use href="#i-${name}"></use></svg>`;
const formatBytes=bytes=>{if(bytes<1024)return `${bytes} B`;if(bytes<1048576)return `${(bytes/1024).toFixed(1)} KB`;if(bytes<1073741824)return `${(bytes/1048576).toFixed(1)} MB`;return `${(bytes/1073741824).toFixed(2)} GB`};
const stem=name=>name.replace(/\.[^.]+$/,"")||"document";
const badge=name=>`<span class="badge">${icon(name)}</span>`;
const toolTotal=Object.keys(TOOLS).length;
// A "choice" is [label, endpoint, extra headers, how the files are sent].
const direct=(label,endpoint,headers)=>[label,endpoint,headers||{},"direct"];
const listed=(label,endpoint,headers)=>[label,endpoint,headers||{},"form"];
const job=(label,endpoint,headers)=>[label,endpoint,headers||{},"job"];
const joined=(label,endpoint,headers)=>[label,endpoint,headers||{},"join"];
const asData=(label,format)=>listed(label,"api/data",{"X-Format":format});
const toPictures=[listed("JPG","api/any-to-jpg"),listed("PNG","api/any-to-png")];
const toPdf=listed("PDF","api/any-to-pdf");
const toZip=listed("ZIP","api/zip");
const tableChoice=["Excel","api/convert",{},"table"];
const audioChoices=["MP3","M4A","WAV","OGG","FLAC"].map(name=>job(name,"api/audio-convert",{"X-Format":name.toLowerCase()}));
const PDF_IMAGE_CHOICES=[direct("JPG","api/jpeg"),direct("PNG","api/png"),direct("TIFF","api/tiff"),direct("BMP","api/bmp"),listed("Pictures inside","api/pdf-pictures")];
const PDF_TEXT_CHOICES=[direct("Text","api/text"),direct("Markdown","api/markdown"),direct("HTML","api/html"),direct("CSV","api/csv"),direct("JSON","api/pdf-to-json")];
const DATA_CHOICES={
  csv:[direct("Excel","api/csv-to-xlsx"),asData("JSON","json"),asData("TSV","tsv")],
  tsv:[asData("Excel","xlsx"),asData("CSV","csv"),asData("JSON","json")],
  xlsx:[direct("CSV","api/xlsx-to-csv"),direct("JSON","api/xlsx-to-json")],
  json:[direct("CSV","api/json-to-csv"),asData("XML","xml")],
  xml:[asData("JSON","json")]
};
const smallerPdf=direct("Make smaller","api/compress-pdf");
const smallerPicture=listed("Make smaller","api/image-compress");
const smallerOffice=listed("Make smaller","api/office-compress");
const smallerVideo=job("Make smaller","api/video-compress");
const smallerAudio=job("Make smaller","api/audio-compress");
const ANY_CHOICES={
  pdf:[smallerPdf,direct("Word","api/docx"),tableChoice,direct("PowerPoint","api/pptx"),...PDF_IMAGE_CHOICES.slice(0,2),...PDF_TEXT_CHOICES,...PDF_IMAGE_CHOICES.slice(2)],
  docx:[smallerOffice,toPdf,direct("Text","api/docx-to-text"),direct("HTML","api/docx-to-html"),...toPictures],
  office:[toPdf,...toPictures],
  epub:[toPdf,listed("Text","api/epub-to-text")],
  xlsx:[smallerOffice,toPdf,...DATA_CHOICES.xlsx,...toPictures],
  csv:[...DATA_CHOICES.csv,toPdf,...toPictures],
  tsv:[...DATA_CHOICES.tsv,toPdf],
  json:[...DATA_CHOICES.json,toPdf,...toPictures],
  xml:[...DATA_CHOICES.xml,toPdf],
  text:[toPdf,...toPictures],
  srt:[listed("VTT","api/subtitles")],
  vtt:[listed("SRT","api/subtitles")],
  picture:[smallerPicture,toPdf,...["JPG","PNG","WebP","AVIF","TIFF","BMP","ICO"].map(name=>listed(name,"api/image-convert",{"X-Image-Format":name==="JPG"?"jpeg":name.toLowerCase()}))],
  svg:[["PNG","",{},"svg"]],
  video:[smallerVideo,...["MP4","WebM","MOV","MKV"].map(name=>job(name,"api/video-convert",{"X-Format":name.toLowerCase()})),job("GIF","api/video-gif"),job("Pictures","api/video-frames"),...audioChoices],
  audio:[smallerAudio,...audioChoices],
  gif:[job("Make smaller","api/video-compress-gif"),job("MP4","api/video-convert",{"X-Format":"mp4"}),job("WebM","api/video-convert",{"X-Format":"webm"}),toZip],
  archive:[["See inside","",{},"open"]],
  other:[toZip]
};
const extensionOf=name=>name.slice(name.lastIndexOf(".")).toLowerCase();
function fileKind(name){
  const ext=extensionOf(name),bare=ext.slice(1);
  if(["pdf","docx","xlsx","csv","tsv","json","xml","svg","epub","srt","vtt","gif"].includes(bare))return bare;
  if(bare==="zip"||bare==="7z")return "archive";
  if(PICTURE_TYPES.split(",").includes(ext))return "picture";
  if(VIDEO_TYPES.split(",").includes(ext))return "video";
  if(AUDIO_TYPES.split(",").includes(ext))return "audio";
  if(OFFICE_TYPES.split(",").includes(ext))return "office";
  if([".txt",".text",".md",".markdown",".html",".htm"].includes(ext))return "text";
  return "other";
}
// What the chosen files can become.
function anyChoices(list){
  const kinds=list.map(file=>fileKind(file.name)),all=kind=>kinds.every(item=>item===kind);
  if(list.length===1){
    const [file]=list,found=ANY_CHOICES[kinds[0]];
    // text can be read out of pictures the table reader understands
    if(extensionOf(file.name)===".pptx")return [smallerOffice,...found];
    return kinds[0]==="picture"&&TOOLS.imageExcel.accept.split(",").includes(extensionOf(file.name))?[...found,tableChoice]:found;
  }
  if(all("video"))return [joined("One joined video","api/video-join")];
  if(all("audio"))return ["MP3","M4A","WAV"].map(name=>joined(`One joined ${name}`,"api/audio-join",{"X-Format":name.toLowerCase()}));
  if(kinds.some(kind=>["video","audio","svg","gif","archive","other"].includes(kind)))return [toZip];
  const pictures=all("picture")?[listed("Make each smaller","api/image-compress"),listed("Animated GIF","api/pictures-to-gif"),listed("One tall picture","api/image-join")]:[];
  const first=all("pdf")?listed("One merged PDF","api/merge-pdf"):listed("One PDF","api/any-to-pdf");
  return [first,...pictures,...toPictures,toZip];
}
function renderChoices(){
  const options=$("#toolOptions"),tool=TOOLS[currentTool];options.hidden=!files.length;options.innerHTML="";
  if(!files.length)return;
  const title=document.createElement("div"),grid=document.createElement("div");
  title.className="choice-title";title.textContent=tool.family?"Format":"Turn into";grid.className="choice-grid";
  tool.choices(files).forEach(choice=>{
    const button=document.createElement("button");button.type="button";button.className="secondary choice";button.textContent=choice[0];
    button.disabled=busy;button.onclick=()=>runTool(choice);grid.append(button);
  });
  options.append(title,grid);
}
// "Keep it under N MB": preset buttons fill the box; an empty box means "go by the level".
function addSizeChoice(presets){
  const box=document.createElement("div"),title=document.createElement("div"),row=document.createElement("div"),input=document.createElement("input");
  box.className="size-choice";title.className="choice-title";title.textContent="Or keep it under";row.className="choice-grid";
  input.id="targetSize";input.type="number";input.min="0.02";input.step="any";input.placeholder="other MB";input.setAttribute("aria-label","Maximum size in MB");
  const buttons=[["",  "Any size"],...presets.map(value=>[String(value),`${value} MB`])].map(([value,text])=>{
    const button=document.createElement("button");button.type="button";button.className="secondary size";button.textContent=text;button.dataset.value=value;
    button.onclick=()=>{input.value=value;mark()};return button;
  });
  function mark(){buttons.forEach(button=>button.setAttribute("aria-pressed",String(button.dataset.value===input.value)));$("#level").disabled=Boolean(input.value)}
  input.oninput=mark;row.append(...buttons,input);box.append(title,row);$("#toolOptions").append(box);mark();
}
function renderFields(tool){
  const options=$("#toolOptions");options.innerHTML="";
  tool.fields.forEach((field,index)=>{
    const box=document.createElement("div"),label=document.createElement("label"),input=document.createElement(field.options?"select":"input");
    box.className="field";input.id=field.id||`field${index}`;label.htmlFor=input.id;label.textContent=field.label;
    if(field.options)field.options.forEach(([value,text])=>input.append(new Option(text,value)));
    else{input.type=field.type||"text";input.placeholder=field.placeholder||"";input.autocomplete=field.type==="password"?"new-password":"off"}
    if(field.value!==undefined)input.value=field.value;
    if(tool.noFile)input.oninput=renderFiles;
    box.append(label,input);options.append(box);
  });
}
// ---- Open ZIP: read entirely in the browser, nothing is uploaded ----
async function zipEntries(file){
  const tail=new DataView(await file.slice(Math.max(0,file.size-65557)).arrayBuffer());
  let end=tail.byteLength-22;while(end>=0&&tail.getUint32(end,true)!==0x06054b50)end--;
  if(end<0)throw new Error("This file is not a readable ZIP.");
  const count=tail.getUint16(end+10,true),size=tail.getUint32(end+12,true),start=tail.getUint32(end+16,true);
  if(count===0xffff||start===0xffffffff)throw new Error("This ZIP is too large to open here.");
  const bytes=await file.slice(start,start+size).arrayBuffer(),view=new DataView(bytes),entries=[];
  for(let at=0,i=0;i<count&&at+46<=view.byteLength;i++){
    const flags=view.getUint16(at+8,true),nameLength=view.getUint16(at+28,true);
    const name=new TextDecoder().decode(new Uint8Array(bytes,at+46,nameLength));
    if(!name.endsWith("/"))entries.push({name,locked:Boolean(flags&1),method:view.getUint16(at+10,true),
      packed:view.getUint32(at+20,true),size:view.getUint32(at+24,true),offset:view.getUint32(at+42,true)});
    at+=46+nameLength+view.getUint16(at+30,true)+view.getUint16(at+32,true);
  }
  return entries;
}
async function zipExtract(file,entry){
  if(entry.locked)throw new Error("This file is locked with a password.");
  if(entry.method!==0&&entry.method!==8)throw new Error("This kind of compression cannot be opened here.");
  const header=new DataView(await file.slice(entry.offset,entry.offset+30).arrayBuffer());
  const from=entry.offset+30+header.getUint16(26,true)+header.getUint16(28,true),packed=file.slice(from,from+entry.packed);
  return entry.method===0?packed:await new Response(packed.stream().pipeThrough(new DecompressionStream("deflate-raw"))).blob();
}
async function openArchive(file,password,operation){
  const plain=!file.name.toLowerCase().endsWith(".7z")&&!(await zipEntries(file)).some(entry=>entry.locked);
  if(!plain){
    const body=new FormData();body.append("files",file,file.name);
    const response=await request("api/unpack",{method:"POST",headers:{"X-Password":encodeURIComponent(password)},body});
    file=await response.blob();if(operation!==operationId)return;
  }
  await showZip(file,operation);
}
async function showZip(file,operation){
  const entries=await zipEntries(file);if(operation!==operationId)return;
  $("#zipMeta").textContent=`${entries.length} ${entries.length===1?"file":"files"}`+(entries.length>500?" · showing the first 500":"");
  $("#zipList").replaceChildren(...entries.slice(0,500).map(entry=>{
    const row=document.createElement("div"),copy=document.createElement("div"),name=document.createElement("div"),meta=document.createElement("div"),save=document.createElement("button");
    row.className="file-row result-row";name.className="file-name";name.textContent=entry.name;meta.className="file-meta";meta.textContent=formatBytes(entry.size)+(entry.locked?" · locked":"");
    save.type="button";save.className="secondary";save.textContent="Save";
    save.onclick=async()=>{
      try{const url=URL.createObjectURL(await zipExtract(file,entry)),link=document.createElement("a");link.href=url;link.download=entry.name.split(/[\\/]/).pop();link.click();setTimeout(()=>URL.revokeObjectURL(url),1000);setStatus()}
      catch(error){setStatus(error.message||"That file could not be opened.","error")}
    };
    copy.append(name,meta);row.append(copy,save);return row;
  }));
  $("#zipResult").hidden=false;animateResult($("#zipResult"));
}

const card=id=>{const tool=TOOLS[id];return `<a class="tool-card" href="#${id}" data-tool="${id}" aria-label="${tool.title}" title="${tool.cardDescription||tool.description}">${badge(tool.cardIcon||tool.icon)}<span>${tool.name}</span></a>`};
nav.innerHTML=GROUPS.map(group=>`<section class="group" id="panel-${group.id}" data-group="${group.id}" aria-labelledby="group-${group.id}"><header class="group-head">${badge(group.icon)}<h2 id="group-${group.id}">${group.label}</h2></header><div class="tool-grid">${group.ids.filter(id=>id!=="anyAny").map(card).join("")}</div></section>`).join("");
$("#groupCards").innerHTML=GROUPS.map(group=>`<button type="button" class="group-card" data-open="${group.id}" data-group="${group.id}" aria-expanded="false" aria-controls="panel-${group.id}">${badge(group.icon)}<strong>${group.label}</strong><small>${group.ids.filter(id=>id!=="anyAny").length} tools</small></button>`).join("");

function filterTools(){
  const words=search.value.trim().toLowerCase().split(/\s+/).filter(Boolean);let visible=0;
  nav.querySelectorAll(".group").forEach(group=>{
    const included=words.length>0||group.dataset.group===openGroup;let groupVisible=0;
    group.querySelectorAll("[data-tool]").forEach(link=>{
      const tool=TOOLS[link.dataset.tool],text=`${tool.name} ${tool.title} ${tool.formats} ${tool.keywords||""} ${tool.description}`.toLowerCase(),match=included&&words.every(word=>text.includes(word));
      link.hidden=!match;if(match){groupVisible++}
    });
    group.hidden=groupVisible===0;visible+=groupVisible;
  });
  $("#groupCards").hidden=words.length>0;
  $("#groupCards").querySelectorAll("[data-open]").forEach(button=>button.setAttribute("aria-expanded",String(button.dataset.open===openGroup)));
  $("#noResults").hidden=!words.length||visible>0;
  $("#homeDrop").hidden=words.length>0;
  $("#home").classList.toggle("has-open",Boolean(openGroup));
}
filterTools();  // every group starts closed

// The opened group's tools slide in one after another.
function revealGroup(panel){
  if(document.body.dataset.input!=="keyboard"&&!matchMedia("(prefers-reduced-motion: reduce)").matches){
    const frames=[{opacity:0,transform:"translateY(14px)"},{opacity:1,transform:"translateY(0)"}],easing="cubic-bezier(.23,1,.32,1)";
    panel.animate(frames,{duration:260,easing});
    panel.querySelectorAll(".tool-card").forEach((link,index)=>link.animate(frames,{duration:300,delay:40+index*22,easing,fill:"backwards"}));
  }
  if(panel.getBoundingClientRect().top>innerHeight-160)panel.scrollIntoView({block:"start",behavior:matchMedia("(prefers-reduced-motion: reduce)").matches?"auto":"smooth"});
}

function setStatus(message="",type=""){
  const status=$("#status");status.textContent="";status.className=`status ${type}`.trim();status.hidden=!message;
  status.setAttribute("role",type==="error"?"alert":"status");
  if(!message)return;
  const mark=document.createElement("span");mark.className="status-icon";mark.innerHTML=icon(type==="error"?"alert":type==="success"?"check":"info");
  status.append(mark,document.createTextNode(message));
}
function renderModes(tool,id){
  const box=$("#modeTabs");box.hidden=!tool.family;box.innerHTML="";
  if(!tool.family)return;
  const title=document.createElement("div"),row=document.createElement("div");title.className="choice-title";title.innerHTML=icon("swap")+"<span>Turn into</span>";row.className="choice-grid";
  tool.family.members.forEach(([member,label])=>{
    const button=document.createElement("button");button.type="button";button.className="secondary size";button.textContent=label;button.dataset.mode=member;
    button.setAttribute("aria-pressed",String(member===id));button.onclick=()=>switchMode(member);row.append(button);
  });
  box.append(title,row);
}
function switchMode(id){
  if(busy||id===currentTool)return;
  const keep=files.slice();history.replaceState(null,"","#"+id);route();addFiles(keep);
  $(`#modeTabs [data-mode="${id}"]`).focus({preventScroll:true});
}
function setTool(id){
  if(!TOOLS[id])return;
  operationId++;if(controller)controller.abort();controller=null;busy=false;
  $("#cancelButton").hidden=true;$("#chooseFiles").disabled=false;fileInput.disabled=false;$("#progress").hidden=true;
  currentTool=id;files=[];resetWorkspace();
  const tool=TOOLS[id],group=GROUPS.find(item=>item.id===tool.group);
  $("#toolView").dataset.group=group.id;$("#railTitle").innerHTML=icon(group.icon)+"<span>"+group.label+"</span>";
  $("#railList").innerHTML=group.ids.map(other=>`<a class="rail-link" href="#${other}" data-tool="${other}"${other===cardOf(id)?' aria-current="true"':""}>${badge(TOOLS[other].cardIcon||TOOLS[other].icon)}<span>${TOOLS[other].name}</span></a>`).join("");
  $("#toolTitle").textContent=tool.title;
  $("#headerIcon").innerHTML=icon(tool.family?.icon||tool.icon);$("#dropTitle").textContent=tool.drop||(tool.multiple?"Drop your files here":"Drop your document here");
  $("#dropFormats").innerHTML=tool.formats.split(", ").map(format=>`<span>${format}</span>`).join("");$("#runButton").innerHTML=icon("nib")+`<span>${tool.action}</span>`;
  $("#chooseFiles").innerHTML=icon("folder")+`<span>${tool.multiple?"Choose files":"Choose file"}</span>`;
  fileInput.accept=tool.accept;fileInput.multiple=Boolean(tool.multiple);
  const options=$("#toolOptions");options.hidden=!tool.options&&!tool.fields;
  if(tool.fields)renderFields(tool);
  else if(tool.options==="dpi")options.innerHTML='<div class="field"><label for="dpi">Resolution</label><select id="dpi"><option value="100">100 dpi</option><option value="150" selected>150 dpi</option><option value="200">200 dpi</option><option value="300">300 dpi</option></select></div>';
  else if(tool.options==="pages")options.innerHTML='<div class="field"><label for="pages">Pages</label><input id="pages" inputmode="numeric" placeholder="1-3, 5, 8-10" autocomplete="off"></div><div class="field-help">Use commas and ranges, such as 1-3,5.</div>';
  else if(tool.options==="reorder")options.innerHTML='<div class="field"><label for="pages">New page order</label><input id="pages" inputmode="numeric" placeholder="3, 1, 2" autocomplete="off"></div><div class="field-help">List every page exactly once, separated by commas.</div>';
  else if(tool.options==="videoFormat")options.innerHTML='<div class="field"><label for="outFormat">Output format</label><select id="outFormat"><option value="mp4">MP4</option><option value="webm">WebM</option><option value="mov">MOV</option><option value="mkv">MKV</option></select></div>';
  else if(tool.options==="audioFormat")options.innerHTML='<div class="field"><label for="outFormat">Output format</label><select id="outFormat"><option value="mp3">MP3</option><option value="m4a">M4A</option><option value="wav">WAV</option><option value="ogg">OGG</option><option value="flac">FLAC</option></select></div><div class="field"><label for="bitrate">Bitrate</label><select id="bitrate"><option value="128">128 kbps</option><option value="192" selected>192 kbps</option><option value="320">320 kbps</option></select></div>';
  else if(tool.options==="trim")options.innerHTML='<div class="field"><label for="clipStart">Start</label><input id="clipStart" placeholder="0:00" value="" autocomplete="off"></div><div class="field"><label for="clipEnd">End</label><input id="clipEnd" placeholder="end of file" value="" autocomplete="off"></div>';
  else if(tool.options==="gif")options.innerHTML='<div class="field"><label for="clipStart">Start</label><input id="clipStart" placeholder="0:00" value="" autocomplete="off"></div><div class="field"><label for="clipLength">Seconds (max 60)</label><input id="clipLength" placeholder="5" value="5" autocomplete="off"></div><div class="field"><label for="gifWidth">Width</label><select id="gifWidth"><option value="320">320 px</option><option value="480" selected>480 px</option><option value="720">720 px</option></select></div><div class="field"><label for="gifFps">Frames per second</label><select id="gifFps"><option value="8">8</option><option value="10" selected>10</option><option value="15">15</option></select></div>';
  else if(tool.options==="resize")options.innerHTML='<div class="field"><label for="maxWidth">Max width (px)</label><input id="maxWidth" placeholder="1920" value="1920" autocomplete="off"></div><div class="field"><label for="maxHeight">Max height (px)</label><input id="maxHeight" placeholder="any" value="" autocomplete="off"></div>';
  else if(tool.options==="compress")options.innerHTML='<div class="field"><label for="level">Compression</label><select id="level"><option value="light">Light · best quality</option><option value="recommended" selected>Recommended</option><option value="strong">Strong · smallest file</option></select></div>';
  else if(tool.options==="rotation")options.innerHTML='<div class="field"><label for="rotation">Rotation</label><select id="rotation"><option value="90">90°</option><option value="180">180°</option><option value="270">270°</option></select></div>';
  else if(tool.options==="watermark")options.innerHTML='<div class="field"><label for="watermark">Watermark text</label><input id="watermark" maxlength="80" value="CONFIDENTIAL" autocomplete="off"></div><div class="field"><label for="opacity">Opacity</label><select id="opacity"><option value="0.05">5%</option><option value="0.10">10%</option><option value="0.15" selected>15%</option><option value="0.25">25%</option><option value="0.40">40%</option></select></div><div class="field"><label for="watermarkSize">Size</label><select id="watermarkSize"><option value="small">Small</option><option value="medium" selected>Medium</option><option value="large">Large</option></select></div>';
  else if(tool.options==="pageNumbers")options.innerHTML='<div class="field"><label for="position">Position</label><select id="position"><option value="left">Bottom left</option><option value="center" selected>Bottom center</option><option value="right">Bottom right</option></select></div><div class="field"><label for="startNumber">Start at</label><input id="startNumber" type="number" min="1" step="1" value="1"></div>';
  else if(tool.options==="image")options.innerHTML='<div class="field"><label for="imageFormat">Output format</label><select id="imageFormat"><option value="png">PNG</option><option value="jpeg">JPEG</option><option value="webp">WebP</option><option value="avif">AVIF</option><option value="bmp">BMP</option><option value="tiff">TIFF</option><option value="ico">ICO (icon)</option></select></div><div class="field"><label for="imageQuality">Quality</label><select id="imageQuality"><option value="95">High · 95</option><option value="85" selected>Balanced · 85</option><option value="70">Smaller · 70</option></select></div><div class="field-help">Quality applies to JPEG, WebP and AVIF. Multiple files download as a ZIP.</div>';
  if(tool.targets)addSizeChoice(tool.targets);
  renderModes(tool,id);
  dropzone.hidden=Boolean(tool.noFile);$("#runButton").hidden=Boolean(tool.choices);
  renderFiles();
}
// The URL hash picks the view: "#merge" opens a tool, anything else shows the grouped home screen.
// Going home keeps the open tool's files and result; opening another tool resets them.
function route(){
  const id=location.hash.slice(1),open=Object.hasOwn(TOOLS,id),wasHome=!$("#home").hidden;
  if(open&&wasHome)homeScroll=scrollY;
  if(open&&id!==currentTool)setTool(id);
  $("#home").hidden=open;$("#toolView").hidden=!open;
  document.title=open?`${TOOLS[id].title} — Qilvestoir`:"Qilvestoir — Never leaves the room.";
  if(open){
    search.value="";filterTools();scrollTo(0,0);
    const current=$("#railList [aria-current]");$("#railList").scrollLeft=current.offsetLeft-$("#railList").offsetLeft-8;
    $("#toolTitle").focus({preventScroll:true});
  }else if(!wasHome)scrollTo(0,homeScroll);
  if(!open)renderResults();
}
function goHome(){if(!$("#home").hidden)return;history.pushState(null,"",location.pathname+location.search);route()}

// Which results are this browser's. The server never lists jobs, so one visitor cannot see another's.
const RESULTS_KEY="qilvestoir-results";
function savedResults(){try{const list=JSON.parse(localStorage.getItem(RESULTS_KEY));return Array.isArray(list)?list:[]}catch(e){return []}}
function saveResults(list){try{localStorage.setItem(RESULTS_KEY,JSON.stringify(list))}catch(e){}}
const forgetResult=job=>saveResults(savedResults().filter(id=>id!==job));
const timeLeft=seconds=>seconds>=86400?`${Math.floor(seconds/86400)} d ${Math.floor(seconds%86400/3600)} h`:seconds>=3600?`${Math.floor(seconds/3600)} h`:`${Math.max(1,Math.round(seconds/60))} min`;
let resultsRender=0;
async function renderResults(){
  const turn=++resultsRender,rows=[];
  for(const job of savedResults()){
    let response,status;
    try{response=await fetch(`api/jobs/${job}`,{cache:"no-store"});status=await response.json()}catch(e){continue}
    if(response.status===404||status.state==="error"){forgetResult(job);continue}
    if(!response.ok||status.state!=="done")continue;
    const row=document.createElement("div");row.className="file-row result-row";
    const copy=document.createElement("div"),name=document.createElement("div"),meta=document.createElement("div");
    name.className="file-name";name.textContent=status.filename;meta.className="file-meta";
    meta.textContent=`${formatBytes(status.size)} · deleted in ${timeLeft(status.expires_in)}`;copy.append(name,meta);
    const actions=document.createElement("div");actions.className="file-actions";
    const link=document.createElement("a");link.className="secondary";link.href=`api/jobs/${job}/result`;link.download=status.filename;link.textContent="Download";
    const remove=document.createElement("button");remove.type="button";remove.className="icon-button danger";remove.innerHTML=icon("x");remove.title="Delete now";remove.setAttribute("aria-label",`Delete ${status.filename} now`);
    remove.onclick=async()=>{if(!confirm(`Delete ${status.filename} for good?`))return;try{await fetch(`api/jobs/${job}/cancel`,{method:"POST"})}catch(e){return}forgetResult(job);renderResults()};
    actions.append(link,remove);row.append(copy,actions);rows.push(row);
  }
  if(turn!==resultsRender)return;
  $("#resultList").replaceChildren(...rows);$("#results").hidden=rows.length===0;
}
function resetWorkspace(){
  files=[];if(outUrl){URL.revokeObjectURL(outUrl);outUrl=null}
  $("#tableResult").hidden=true;$("#fileResult").hidden=true;$("#zipResult").hidden=true;$("#progress").hidden=true;$("#preview").hidden=true;
  setStatus();renderFiles();
}
function validFile(file){
  const tool=TOOLS[currentTool],extensions=tool.accept.split(",");
  return !tool.accept||extensions.some(extension=>file.name.toLowerCase().endsWith(extension));
}
function addFiles(incoming){
  if(busy)return;
  const tool=TOOLS[currentTool],rejected=[];
  for(const file of incoming){
    if(!validFile(file)){rejected.push(file.name);continue}
    if(file.size===0){rejected.push(file.name);continue}
    const duplicate=files.some(item=>item.name===file.name&&item.size===file.size&&item.lastModified===file.lastModified);
    if(!duplicate)files.push(file);
  }
  if(!tool.multiple&&files.length>1)files=[files[files.length-1]];
  const total=files.reduce((sum,file)=>sum+file.size,0);
  const media=isMedia(tool)||(currentTool==="anyAny"&&files.length>0&&(["video","audio"].includes(fileKind(files[0].name))&&files.every(file=>fileKind(file.name)===fileKind(files[0].name))));
  if(total>(media?MAX_MEDIA:MAX_UPLOAD)){files=[];setStatus(`Uploads are limited to ${gbLabel(media?MAX_MEDIA:MAX_UPLOAD)}.`,"error")}
  else if(rejected.length)setStatus(`The ink smudged. That format isn't supported yet. (${rejected.join(", ")})`,"error");
  else setStatus();renderFiles();
}
function renderFiles(){
  const list=$("#fileList"),tool=TOOLS[currentTool];list.innerHTML="";list.hidden=files.length===0;
  files.forEach((file,index)=>{
    const row=document.createElement("div");row.className="file-row";
    const badge=document.createElement("div");badge.className="badge";badge.innerHTML=icon(tool.icon);
    const copy=document.createElement("div");copy.minWidth=0;
    const name=document.createElement("div");name.className="file-name";name.textContent=file.name;
    const meta=document.createElement("div");meta.className="file-meta";meta.textContent=formatBytes(file.size)+(tool.multiple?` · Position ${index+1}`:"");
    copy.append(name,meta);
    const actions=document.createElement("div");actions.className="file-actions";
    if(tool.ordered&&index>0){const up=document.createElement("button");up.type="button";up.className="icon-button";up.innerHTML=icon("up");up.setAttribute("aria-label",`Move ${file.name} up`);up.disabled=busy;up.onclick=()=>{if(busy)return;const item=files.splice(index,1)[0];files.splice(index-1,0,item);renderFiles()};actions.append(up)}
    if(tool.ordered&&index<files.length-1){const down=document.createElement("button");down.type="button";down.className="icon-button";down.innerHTML=icon("down");down.setAttribute("aria-label",`Move ${file.name} down`);down.disabled=busy;down.onclick=()=>{if(busy)return;const item=files.splice(index,1)[0];files.splice(index+1,0,item);renderFiles()};actions.append(down)}
    const remove=document.createElement("button");remove.type="button";remove.className="icon-button danger";remove.innerHTML=icon("x");remove.setAttribute("aria-label",`Remove ${file.name}`);remove.disabled=busy;remove.onclick=()=>{if(busy)return;files.splice(index,1);renderFiles()};actions.append(remove);
    row.append(badge,copy,actions);list.append(row);
  });
  if(tool.choices)renderChoices();
  $("#modeTabs").querySelectorAll("button").forEach(button=>button.disabled=busy);
  const enough=tool.noFile?Boolean($("#qrText")?.value.trim()):files.length>=(tool.minFiles||1);$("#runButton").disabled=!enough||busy;
  $("#selectionHint").textContent=!files.length?"":!enough?`Add ${(tool.minFiles||1)-files.length} more`:`${files.length} ${files.length===1?"file":"files"} ready`;
}
function beginBusy(label,keepResults=false){
  const operation=++operationId;if(controller)controller.abort();controller=new AbortController();busy=true;
  $("#runButton").disabled=true;$("#cancelButton").hidden=false;$("#chooseFiles").disabled=true;fileInput.disabled=true;
  setProgress(label,null);$("#progress").hidden=false;if(!keepResults){$("#tableResult").hidden=true;$("#fileResult").hidden=true;$("#zipResult").hidden=true}setStatus();renderFiles();
  return operation;
}
function endBusy(operation){
  if(operation!==operationId)return;
  busy=false;controller=null;$("#cancelButton").hidden=true;$("#chooseFiles").disabled=false;fileInput.disabled=false;$("#progress").hidden=true;renderFiles();
}
function setProgress(label,fraction){
  const bar=$("#progress .progress-bar"),measured=fraction!==null;
  $("#progressLabel").textContent=measured?`${label} ${Math.floor(fraction*100)}%`:label;
  bar.classList.toggle("measured",measured);bar.style.width=measured?`${fraction*100}%`:"";
}
// XMLHttpRequest, because fetch cannot report how much of a large upload has gone.
function uploadMedia(url,headers,file,signal){
  return new Promise((resolve,reject)=>{
    const xhr=new XMLHttpRequest(),abort=()=>xhr.abort();
    xhr.open("POST",url);Object.entries(headers).forEach(([name,value])=>xhr.setRequestHeader(name,value));
    xhr.upload.onprogress=event=>{if(event.lengthComputable&&!signal.aborted)setProgress("Uploading…",event.loaded/event.total)};
    xhr.onload=()=>{let payload={};try{payload=JSON.parse(xhr.responseText)}catch(e){}if(payload.job)resolve(payload.job);else reject(new Error(payload.error||"The upload failed."))};
    xhr.onerror=()=>reject(new Error("The upload was interrupted. Check the connection and try again."));
    xhr.onabort=()=>reject(new DOMException("Cancelled","AbortError"));
    signal.addEventListener("abort",abort);xhr.send(file);
  });
}
async function runMediaJob(url,headers,file){
  const signal=controller.signal,job=await uploadMedia(url,headers,file,signal);
  const cancel=()=>fetch(`api/jobs/${job}/cancel`,{method:"POST"}).catch(()=>{});
  if(signal.aborted){cancel();throw new DOMException("Cancelled","AbortError")}
  signal.addEventListener("abort",cancel);
  saveResults([job,...savedResults().filter(id=>id!==job)]);  // remembered from the start, in case of a reload
  try{
    let failures=0;
    for(;;){
      let status;
      try{
        const response=await fetch(`api/jobs/${job}`,{signal,cache:"no-store"});status=await response.json();
        if(!response.ok)throw Object.assign(new Error(status.error||"The ink smudged. The transcription failed."),{final:true});
        failures=0;
      }catch(error){
        if(error.final||error.name==="AbortError"||++failures>10)throw error;  // ride out short network drops
        await new Promise(done=>setTimeout(done,2000));continue;
      }
      if(status.state==="error")throw new Error(status.error);
      if(status.state==="done")return {...status,job};
      setProgress(status.state==="queued"?"Waiting for the scribe…":"Transcribing…",status.state==="running"?status.progress:null);
      await new Promise(done=>setTimeout(done,1000));
    }
  }finally{signal.removeEventListener("abort",cancel)}
}
// The result is downloaded straight from the server, so a large file never has to fit in the page.
function showJobResult(status){
  if(outUrl){URL.revokeObjectURL(outUrl);outUrl=null}
  const url=`api/jobs/${status.job}/result`;
  $("#downloadFile").href=url;$("#downloadFile").download=status.filename;$("#downloadLabel").textContent=`Download ${status.filename}`;
  $("#fileMeta").textContent=`${formatBytes(status.size)} · kept for 2 days`;
  const note=$("#fileNote");note.textContent=status.method||"";note.hidden=!status.method;
  const preview=$("#preview"),show=status.mime==="image/gif"&&status.size<30*1048576;preview.hidden=!show;if(show)preview.src=url;
  $("#fileResult").hidden=false;animateResult($("#fileResult"));
}
// A large upload pauses until it is its turn; meanwhile, ask where it stands.
function watchLine(name){
  let stopped=false;
  const timer=setInterval(async()=>{
    try{
      const {position}=await (await fetch(`api/line/${name}`,{cache:"no-store"})).json();
      if(!stopped&&position!==null)setProgress(position?`Waiting in line: you are number ${position}`:"Uploading and transcribing…",null);
    }catch(error){}
  },1500);
  return ()=>{stopped=true;clearInterval(timer)};
}
async function request(url,options){
  const body=options?.body,size=body instanceof FormData?[...body.values()].reduce((sum,value)=>sum+(value.size||0),0):body?.size||0;
  let unwatch=()=>{};
  if(size>200*1024*1024){
    const name=Math.random().toString(36).slice(2);
    options={...options,headers:{...options.headers,"X-Line":name}};unwatch=watchLine(name);
  }
  let response;
  try{response=await fetch(url,{...options,signal:controller?.signal})}finally{unwatch()}
  const type=response.headers.get("content-type")||"";
  // a converted .json file also has a JSON type; only replies without a file name are messages
  if(type.includes("json")&&!response.headers.get("X-Filename")){const payload=await response.json();if(!response.ok||payload.error)throw new Error(payload.error||"The ink smudged. The transcription failed.");return payload}
  if(!response.ok)throw new Error("The ink smudged. The transcription failed. Please try again.");return response;
}
function animateResult(card){
  if(document.body.dataset.input==="keyboard"||matchMedia("(prefers-reduced-motion: reduce)").matches)return;
  card.animate([{opacity:0,transform:"translateY(8px) scale(.985)"},{opacity:1,transform:"translateY(0) scale(1)"}],{duration:240,easing:"cubic-bezier(.23,1,.32,1)"});
}
function fallbackName(tool,blobType,sourceName="document"){
  const base=stem(sourceName);
  if(currentTool==="merge")return "merged.pdf";
  const extensions={docx:"docx",pptx:"pptx",jpeg:blobType==="application/zip"?"jpeg.zip":"jpg",png:blobType==="application/zip"?"png.zip":"png",tiff:"tiff",bmp:blobType==="application/zip"?"bmp.zip":"bmp",text:"txt",csv:"csv",html:"html",markdown:"md",pdfJson:"json",textPdf:"pdf",markdownPdf:"pdf",htmlPdf:"pdf",split:"split.zip",compress:"compressed.pdf",watermark:"watermarked.pdf",pageNumbers:"numbered.pdf",extract:"pages.pdf",delete:"pages-removed.pdf",reorder:"reordered.pdf",rotate:"rotated.pdf",docxText:"txt",docxHtml:"html",xlsxCsv:blobType==="application/zip"?"csv.zip":"csv",xlsxJson:"json",csvXlsx:"xlsx",jsonCsv:"csv"};
  if(currentTool==="imageConvert"){const format=$("#imageFormat").value,extension=format==="jpeg"?"jpg":format;return blobType==="application/zip"?`${base}_${extension}.zip`:`${base}.${extension}`}
  return `${base}.${extensions[currentTool]||"pdf"}`;
}
function showFileResult(blob,filename,method,pages,sourceName="document",rows=null){
  if(outUrl)URL.revokeObjectURL(outUrl);outUrl=URL.createObjectURL(blob);
  const tool=TOOLS[currentTool];filename=filename||fallbackName(tool,blob.type,sourceName);
  $("#downloadFile").href=outUrl;$("#downloadFile").download=filename;$("#downloadLabel").textContent=`Download ${filename}`;
  const countValue=rows??pages,unit=rows!==null?"row":currentTool==="pptx"?"slide":"page",count=countValue!==null&&countValue!==""?` · ${countValue} ${Number(countValue)===1?unit:`${unit}s`}`:"";
  $("#fileMeta").textContent=`${formatBytes(blob.size)}${count}`;
  const note=$("#fileNote");note.textContent=method||"";note.hidden=!method;
  const preview=$("#preview"),isImage=blob.type.startsWith("image/");preview.hidden=!isImage;if(isImage)preview.src=outUrl;
  $("#fileResult").hidden=false;animateResult($("#fileResult"));
}
function renderTable(payload,sourceName){
  tableSource=stem(sourceName||files[0]?.name||"table");$("#tableMeta").textContent=`${payload.method} · ${payload.rows.length} ${payload.rows.length===1?"row":"rows"}`;
  const notes=$("#tableNotes");notes.innerHTML="";notes.hidden=!payload.notes.length;
  if(payload.notes.length){const list=document.createElement("ul");payload.notes.slice(0,12).forEach(text=>{const item=document.createElement("li");item.textContent=text;list.append(item)});if(payload.notes.length>12){const item=document.createElement("li");item.textContent=`… and ${payload.notes.length-12} more`;list.append(item)}notes.append(list)}
  const table=$("#tbl");table.innerHTML="";const head=table.insertRow();head.insertCell().outerHTML="<th></th>";
  payload.columns.forEach(column=>{const cell=document.createElement("th");cell.contentEditable="true";cell.textContent=column;head.append(cell)});
  const dates=table.insertRow();dates.className="dt";dates.insertCell();
  payload.columns.forEach((_,index)=>{const cell=dates.insertCell(),label=document.createElement("label"),checkbox=document.createElement("input");checkbox.type="checkbox";checkbox.checked=payload.date_cols.includes(index);label.append(checkbox," date");cell.append(label)});
  payload.rows.forEach(row=>{const tr=table.insertRow(),remove=tr.insertCell();remove.className="x";remove.textContent="×";remove.title="Remove row";remove.onclick=()=>tr.remove();row.forEach(value=>{const cell=tr.insertCell();cell.contentEditable="true";cell.textContent=value})});
  $("#tableResult").hidden=false;animateResult($("#tableResult"));
}
function collect(){
  const rows=[...$("#tbl").rows],columns=[...rows[0].cells].slice(1).map(cell=>cell.textContent.trim());
  const dateCols=[...rows[1].cells].slice(1).map((cell,index)=>cell.querySelector("input").checked?index:-1).filter(index=>index>=0);
  return {columns,rows:rows.slice(2).map(row=>[...row.cells].slice(1).map(cell=>cell.textContent.trim())),date_cols:dateCols};
}
// An SVG drawn through <img> cannot run scripts or load outside files, so no server is needed.
async function svgToPng(file,width){
  if(!Number.isInteger(width)||width<1||width>8000)throw new Error("Width must be a whole number from 1 to 8000.");
  const parsed=new DOMParser().parseFromString(await file.text(),"image/svg+xml"),svg=parsed.documentElement;
  if(svg.nodeName!=="svg"||parsed.querySelector("parsererror"))throw new Error("This file is not a readable SVG.");
  const box=(svg.getAttribute("viewBox")||"").trim().split(/[\s,]+/).map(Number);
  const size=name=>{const value=svg.getAttribute(name)||"";return value.endsWith("%")?0:parseFloat(value)};
  const sourceWidth=box.length===4&&box[2]>0?box[2]:size("width"),sourceHeight=box.length===4&&box[3]>0?box[3]:size("height");
  if(!(sourceWidth>0&&sourceHeight>0))throw new Error("This SVG does not say how big it is.");
  if(box.length!==4)svg.setAttribute("viewBox",`0 0 ${sourceWidth} ${sourceHeight}`);
  const height=Math.max(1,Math.round(width*sourceHeight/sourceWidth));
  if(height>8000)throw new Error("The PNG would be too tall. Use a smaller width.");
  svg.setAttribute("width",width);svg.setAttribute("height",height);
  const url=URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(svg)],{type:"image/svg+xml"}));
  try{
    const image=new Image();image.src=url;await image.decode();
    const canvas=document.createElement("canvas");canvas.width=width;canvas.height=height;
    canvas.getContext("2d").drawImage(image,0,0,width,height);
    const png=await new Promise(resolve=>canvas.toBlob(resolve,"image/png"));
    if(!png)throw new Error("The PNG is too large for this browser. Use a smaller width.");
    return png;
  }finally{URL.revokeObjectURL(url)}
}
async function sendForFile(operation,url,options,sourceName){
  const response=await request(url,options);
  if(operation!==operationId)return;const blob=await response.blob();
  if(operation!==operationId)return;
  let filename=response.headers.get("X-Filename");if(filename)filename=decodeURIComponent(filename);
  showFileResult(blob,filename,response.headers.get("X-Method"),response.headers.get("X-Pages"),sourceName,response.headers.get("X-Rows"));
}
async function runTool(choice){
  if(busy)return;const tool=TOOLS[currentTool];
  if(!tool.noFile&&files.length<(tool.minFiles||1)){setStatus(`Choose at least ${tool.minFiles||1} ${tool.minFiles>1?"files":"file"} first.`,"error");return}
  if((tool.options==="pages"||tool.options==="reorder")&&!$("#pages").value.trim()){setStatus(tool.options==="reorder"?"Enter every page in the new order, such as 3,1,2.":"Enter the pages you want to use, such as 1-3,5.","error");$("#pages").focus();return}
  if(tool.options==="watermark"&&!$("#watermark").value.trim()){setStatus("Enter watermark text.","error");$("#watermark").focus();return}
  const sourceFiles=[...files],sourceName=sourceFiles[0]?.name||"document";
  const operation=beginBusy("Transcribing…");
  try{
    if(tool.local){
      await openArchive(sourceFiles[0],$("#field0")?.value||"",operation);
    }else if(choice?.[3]==="open"){
      await openArchive(sourceFiles[0],"",operation);
    }else if(choice?.[3]==="svg"){
      const png=await svgToPng(sourceFiles[0],1024);if(operation!==operationId)return;
      showFileResult(png,`${stem(sourceName)}.png`,"Rendered by your browser; the file was not uploaded",null,sourceName);
    }else if(currentTool==="xlsx"||currentTool==="imageExcel"||choice?.[3]==="table"){
      const payload=await request("api/convert",{method:"POST",headers:{"X-Filename":encodeURIComponent(sourceName)},body:sourceFiles[0]});
      if(operation!==operationId)return;tableFile=sourceFiles[0];renderTable(payload,sourceName);
    }else if(choice||tool.fields||tool.send||tool.join){
      // choices say how to send; other tools with their own settings use their fields
      const [,endpoint,extra,send]=choice||[null,tool.endpoint,{},tool.join?"join":isMedia(tool)?"job":"form"],headers={...extra};
      (choice?[]:tool.fields||[]).forEach((field,index)=>{if(field.header)headers[field.header]=encodeURIComponent($(`#${field.id||`field${index}`}`).value)});
      let body=sourceFiles[0];
      if(send==="form"){
        body=new FormData();
        if(tool.noFile)body.append("files",new Blob([$("#qrText").value.trim()]),"qr.txt");
        else sourceFiles.forEach(file=>body.append("files",file,file.name));
      }else headers["X-Filename"]=encodeURIComponent(sourceName);
      if(send==="join"){body=new Blob(sourceFiles);headers["X-Sizes"]=sourceFiles.map(file=>file.size).join(",")}
      if(send==="job"||send==="join"){const status=await runMediaJob(endpoint,headers,body);if(operation===operationId)showJobResult(status);return}
      await sendForFile(operation,endpoint,{method:"POST",headers,body},sourceName);
    }else{
      let body,headers={};
      if(tool.multiple||tool.form){const form=new FormData();sourceFiles.forEach(file=>form.append("files",file,file.name));body=form}
      else{body=sourceFiles[0];headers["X-Filename"]=encodeURIComponent(sourceName)}
      if(tool.options==="dpi")headers["X-Dpi"]=$("#dpi").value;
      if(tool.options==="pages"||tool.options==="reorder")headers["X-Pages"]=encodeURIComponent($("#pages").value.trim());
      if(tool.options==="compress")headers["X-Level"]=$("#level").value;
      if(tool.targets&&$("#targetSize").value.trim())headers["X-Target"]=$("#targetSize").value.trim();
      if(tool.options==="rotation")headers["X-Rotation"]=$("#rotation").value;
      if(tool.options==="watermark"){headers["X-Watermark"]=encodeURIComponent($("#watermark").value.trim());headers["X-Opacity"]=$("#opacity").value;headers["X-Watermark-Size"]=$("#watermarkSize").value}
      if(tool.options==="pageNumbers"){headers["X-Position"]=$("#position").value;headers["X-Start"]=$("#startNumber").value}
      if(tool.options==="image"){headers["X-Image-Format"]=$("#imageFormat").value;headers["X-Quality"]=$("#imageQuality").value}
      const endpoints={docx:"api/docx",pptx:"api/pptx",merge:"api/merge-pdf",split:"api/split-pdf",compress:"api/compress-pdf",watermark:"api/watermark-pdf",pageNumbers:"api/page-numbers-pdf",extract:"api/extract-pdf",delete:"api/delete-pdf-pages",reorder:"api/reorder-pdf",rotate:"api/rotate-pdf",imageConvert:"api/image-convert"};
      const header=(name,id)=>{headers[name]=encodeURIComponent($(id).value.trim())};
      if(tool.options==="videoFormat"||tool.options==="audioFormat")header("X-Format","#outFormat");
      if(tool.options==="audioFormat")header("X-Bitrate","#bitrate");
      if(tool.options==="trim"){header("X-Start","#clipStart");header("X-End","#clipEnd")}
      if(tool.options==="gif"){header("X-Start","#clipStart");header("X-Length","#clipLength");header("X-Width","#gifWidth");header("X-Fps","#gifFps")}
      if(tool.options==="resize"){header("X-Width","#maxWidth");header("X-Height","#maxHeight")}
      if(isMedia(tool)){const status=await runMediaJob(tool.endpoint,headers,sourceFiles[0]);if(operation===operationId)showJobResult(status);return}
      await sendForFile(operation,tool.endpoint||endpoints[currentTool],{method:"POST",headers,body},sourceName);
    }
  }catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message||"The ink smudged. The transcription failed.","error")}
  finally{endBusy(operation)}
}
async function downloadTable(){
  if(busy)return;const operation=beginBusy("Preparing your fair copy…",true);
  try{const response=await request("api/xlsx",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(collect())});if(operation!==operationId)return;const blob=await response.blob();if(operation!==operationId)return;const url=URL.createObjectURL(blob),link=document.createElement("a");link.href=url;link.download=`${tableSource}.xlsx`;link.click();setTimeout(()=>URL.revokeObjectURL(url),1000)}
  catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message,"error")}finally{endBusy(operation)}
}
async function rereadWithAi(){
  if(busy||!tableFile)return;const operation=beginBusy("Re-reading with local AI…");
  try{const payload=await request("api/ai",{method:"POST",headers:{"X-Model":encodeURIComponent($("#model").value),"X-Filename":encodeURIComponent(tableFile.name)},body:tableFile});if(operation!==operationId)return;renderTable(payload,tableFile.name)}
  catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message,"error")}finally{endBusy(operation)}
}
$("#groupCards").addEventListener("click",event=>{const button=event.target.closest("[data-open]");if(!button)return;openGroup=openGroup===button.dataset.open?"":button.dataset.open;filterTools();if(openGroup)revealGroup($("#panel-"+openGroup))});
search.oninput=()=>{if(search.value&&$("#home").hidden){const typed=search.value;goHome();search.value=typed;scrollTo(0,0)}filterTools()};
search.onkeydown=event=>{
  if(event.key==="Escape"){search.value="";filterTools()}
  else if(event.key==="Enter"&&search.value.trim()){const first=nav.querySelector("[data-tool]:not([hidden])");if(first)location.hash=first.dataset.tool}
};
document.addEventListener("keydown",event=>{if(event.key==="/"&&!event.target.closest("input,select,textarea,[contenteditable]")){event.preventDefault();search.focus()}});
document.querySelectorAll('a[href="#"]').forEach(link=>link.onclick=event=>{event.preventDefault();search.value="";filterTools();goHome()});
function arrowKeys(container){container.addEventListener("keydown",event=>{if(!["ArrowDown","ArrowRight","ArrowUp","ArrowLeft","Home","End"].includes(event.key))return;event.preventDefault();document.body.dataset.input="keyboard";const links=[...container.querySelectorAll("[data-tool]:not([hidden])")],index=links.indexOf(document.activeElement);let next=index;if(event.key==="Home")next=0;else if(event.key==="End")next=links.length-1;else next=(index+(event.key==="ArrowDown"||event.key==="ArrowRight"?1:-1)+links.length)%links.length;links[next]?.focus()})}
arrowKeys(nav);arrowKeys($("#railList"));
document.addEventListener("pointerdown",()=>document.body.dataset.input="pointer",true);
$("#chooseFiles").onclick=()=>fileInput.click();dropzone.onclick=event=>{if(!event.target.closest("button"))fileInput.click()};
fileInput.onchange=()=>{addFiles(fileInput.files);fileInput.value=""};
let dragDepth=0;dropzone.addEventListener("dragenter",event=>{event.preventDefault();dragDepth++;dropzone.classList.add("over")});dropzone.addEventListener("dragover",event=>event.preventDefault());dropzone.addEventListener("dragleave",()=>{dragDepth=Math.max(0,dragDepth-1);if(!dragDepth)dropzone.classList.remove("over")});dropzone.addEventListener("drop",event=>{event.preventDefault();dragDepth=0;dropzone.classList.remove("over");addFiles(event.dataTransfer.files)});
const appEvents=new EventSource("api/events");
async function quitApp(){
  if(busy){setStatus("Finish or cancel the current transcription before quitting.","error");return}
  if(!confirm("Quit Qilvestoir?"))return;
  $("#quitButton").disabled=true;
  try{await fetch("api/quit",{method:"POST",headers:{"X-Qilvestoir-Quit":"1"}})}catch(e){}
  appEvents.close();
  document.body.innerHTML='<main class="closed-card"><h1>Lamp out.</h1><p>Nothing was kept. Qilvestoir has stopped, so you can close this tab.</p></main>';
}
$("#runButton").onclick=()=>runTool();$("#cancelButton").onclick=()=>controller?.abort();$("#startOverTable").onclick=resetWorkspace;$("#startOverFile").onclick=resetWorkspace;$("#downloadTable").onclick=downloadTable;$("#aiButton").onclick=rereadWithAi;$("#quitButton").onclick=quitApp;
const homeDrop=$("#homeDrop"),homeInput=$("#homeInput");
function openAny(list){
  const chosen=[...list];if(!chosen.length)return;
  history.pushState(null,"","#anyAny");
  if(currentTool==="anyAny"){if(busy){controller?.abort();operationId++;busy=false}resetWorkspace();$("#cancelButton").hidden=true;$("#chooseFiles").disabled=false;fileInput.disabled=false}
  route();addFiles(chosen);
}
homeDrop.onclick=()=>homeInput.click();
homeInput.onchange=()=>{openAny(homeInput.files);homeInput.value=""};
// A file dropped anywhere on the home page counts; elsewhere the browser must not open it.
window.addEventListener("dragover",event=>{event.preventDefault();if(!$("#home").hidden)homeDrop.classList.add("over")});
window.addEventListener("dragleave",event=>{if(!event.relatedTarget)homeDrop.classList.remove("over")});
window.addEventListener("drop",event=>{
  homeDrop.classList.remove("over");
  if(event.defaultPrevented)return;
  event.preventDefault();
  if(!$("#home").hidden)openAny(event.dataTransfer.files);
});
window.addEventListener("hashchange",route);window.addEventListener("popstate",route);
fetch("api/status").then(response=>response.json()).then(status=>{const models=status.ollama||[];if(models.length){const select=$("#model");select.innerHTML="";models.forEach(name=>select.append(new Option(name,name)));select.hidden=false;$("#aiButton").hidden=false}else $("#aiHint").textContent="Ollama not running";}).catch(()=>{});
route();
</script>
</body>
</html>
"""


class AppServer(ThreadingHTTPServer):
    daemon_threads = True

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.viewers = 0
        self.stopping = False
        self._viewer_lock = threading.Lock()
        self._close_timer = None

    def viewer_connected(self):
        with self._viewer_lock:
            if self.stopping:
                return False
            self.viewers += 1
            if self._close_timer is not None:
                self._close_timer.cancel()
                self._close_timer = None
            return True

    def viewer_disconnected(self):
        with self._viewer_lock:
            self.viewers -= 1
            if self.viewers or self.stopping:
                return
            self._close_timer = threading.Timer(TAB_CLOSE_GRACE_SECONDS, self._stop_if_unused)
            self._close_timer.daemon = True
            self._close_timer.start()

    def _stop_if_unused(self):
        if KEEP_ALIVE:  # server deployment: outlive the last closed tab
            return
        with self._viewer_lock:
            self._close_timer = None
            if self.viewers or self.stopping:
                return
            self.stopping = True
        self.shutdown()

    def stop(self):
        with self._viewer_lock:
            if self.stopping:
                return
            self.stopping = True
            if self._close_timer is not None:
                self._close_timer.cancel()
                self._close_timer = None
        threading.Thread(target=self.shutdown, daemon=True).start()


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype, extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():  # header values must be plain one-line ASCII
            self.send_header(k, re.sub(r"[\r\n]+", " ", str(v)).encode("ascii", "replace").decode())
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj).encode(), "application/json; charset=utf-8")

    def _body(self):
        try:
            length = int(self.headers.get("Content-Length", 0))
        except ValueError as error:
            raise RequestError("Invalid upload size.") from error
        if length < 0 or length > MAX_UPLOAD_BYTES:
            raise RequestError(f"Uploads are limited to {gb_label(MAX_UPLOAD_BYTES)}.", 413)
        usual = self.connection.gettimeout()
        self.connection.settimeout(UPLOAD_STALL_SECONDS)
        try:
            body = self.rfile.read(length)
        except TimeoutError as error:
            raise RequestError("The upload stopped arriving. Try again.", 408) from error
        finally:
            self.connection.settimeout(usual)
        if len(body) != length:
            raise RequestError("The upload ended before all files arrived.")
        return body

    def _job_get(self, path):
        job_id, _, action = path.partition("/")
        try:
            status = job_status(job_id)
            if not action:
                self._json(status)
                return
            if action != "result" or status["state"] != "done":
                raise RequestError("This result is not ready.", 404)
            with open(JOBS[job_id]["output"], "rb") as handle:
                self.send_response(200)
                self.send_header("Content-Type", status["mime"])
                self.send_header("Content-Length", str(status["size"]))
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(status['filename'])}")
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                shutil.copyfileobj(handle, self.wfile, 1024 * 1024)
        except RequestError as error:
            self._json({"error": str(error)}, error.status)
        except (OSError, KeyError):  # the download was dropped, or the job was removed meanwhile
            pass

    def _start_media_job(self, function, arguments):
        """Stream the upload to disk, then convert in the background and answer with the job id."""
        try:
            length = int(self.headers.get("Content-Length", 0))
        except ValueError as error:
            raise RequestError("Invalid upload size.") from error
        filename = safe_filename(self.headers.get("X-Filename", "upload"))
        job_id, source = create_job(length)
        try:
            remaining = length
            with open(source, "wb") as handle:
                while remaining:
                    chunk = self.rfile.read(min(remaining, 1024 * 1024))
                    if not chunk:
                        raise RequestError("The upload ended before the whole file arrived.")
                    handle.write(chunk)
                    remaining -= len(chunk)
        except BaseException:
            remove_job(job_id)
            raise
        JOBS[job_id].update(state="queued", seen=time.time())
        threading.Thread(target=run_job, args=(job_id, function, filename, arguments), daemon=True).start()
        self._json({"job": job_id}, 202)

    def do_GET(self):
        if self.path == "/":
            page = PAGE.replace("__MAX_UPLOAD_BYTES__", str(MAX_UPLOAD_BYTES)).replace("__MAX_MEDIA_BYTES__", str(MAX_MEDIA_BYTES))
            if KEEP_ALIVE:
                page = page.replace('id="quitButton"', 'id="quitButton" hidden')
            self._send(200, page.encode(), "text/html; charset=utf-8", {"Cache-Control": "no-store"})
        elif self.path.startswith("/api/jobs/"):
            self._job_get(self.path[len("/api/jobs/"):])
        elif self.path.startswith("/api/line/"):
            self._json({"position": LARGE_UPLOADS.position(self.path[len("/api/line/"):])})
        elif self.path == "/api/status":
            self._json({"ollama": ollama_models()})
        elif self.path == "/api/events":
            if not self.server.viewer_connected():
                self._json({"error": "Qilvestoir is stopping"}, 503)
                return
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream")
            self.send_header("Cache-Control", "no-cache")
            self.end_headers()
            try:
                while not self.server.stopping:
                    self.wfile.write(b": keepalive\n\n")
                    self.wfile.flush()
                    time.sleep(1)
            except OSError:
                pass
            finally:
                self.server.viewer_disconnected()
        else:
            self._send(404, b"not found", "text/plain")

    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", 0))
        except ValueError:
            length = 0  # _body() reports it
        # video and audio go to disk, and have their own queue
        in_memory = not self.path.startswith(("/api/video-", "/api/audio-"))
        convert = self._post
        if in_memory and ISOLATE_CONVERSIONS and ISOLATE_BYTES < length <= MAX_UPLOAD_BYTES:
            convert = lambda: self._post_isolated(length)
        if not (in_memory and LARGE_UPLOAD_BYTES < length <= MAX_UPLOAD_BYTES):
            convert()
            return
        # Nothing is read while waiting, so the sender's upload simply pauses.
        ticket = LARGE_UPLOADS.join(LARGE_UPLOAD_WAIT_SECONDS, self.headers.get("X-Line", ""),
                                    LARGE_UPLOADS_AT_ONCE if length > HUGE_UPLOAD_BYTES else 1)
        if ticket:
            try:
                convert()
            finally:
                LARGE_UPLOADS.leave(ticket)
        else:
            while length > 0:  # read it all, or the browser sees a dropped connection instead of the message
                chunk = self.rfile.read(min(length, 1024 * 1024))
                if not chunk:
                    break
                length -= len(chunk)
            self._json({"error": "The line of large files is too long. Try again later."}, 503)

    def _post_isolated(self, length):
        """Put the upload on disk, let a separate process answer it, then pass the answer on."""
        with tempfile.TemporaryDirectory() as folder:
            source, answer = os.path.join(folder, "upload"), os.path.join(folder, "answer")
            usual = self.connection.gettimeout()
            self.connection.settimeout(UPLOAD_STALL_SECONDS)
            try:
                with open(source, "wb") as handle:
                    while length:
                        chunk = self.rfile.read(min(length, 1024 * 1024))
                        if not chunk:
                            return self._json({"error": "The upload ended before all files arrived."}, 400)
                        handle.write(chunk)
                        length -= len(chunk)
            except TimeoutError:
                return self._json({"error": "The upload stopped arriving. Try again."}, 408)
            finally:
                self.connection.settimeout(usual)
            worker = multiprocessing.get_context("spawn").Process(
                target=CONVERSION_WORKER, args=(self.path, list(self.headers.items()), source, answer), daemon=True)
            worker.start()
            worker.join()
            if worker.exitcode:  # killed, which here means out of memory, or it crashed
                return self._json({"error": OUT_OF_MEMORY}, 507)
            with open(answer, "rb") as handle:
                shutil.copyfileobj(handle, self.wfile, 1024 * 1024)

    def _post(self):
        try:
            if self.path == "/api/quit":
                # A shared server (KEEP_ALIVE) must not be stoppable by whoever can open the page.
                if KEEP_ALIVE or self.headers.get("X-Qilvestoir-Quit") != "1":
                    self._json({"error": "Quit request rejected"}, 403)
                else:
                    self._json({"stopping": True})
                    self.server.stop()
            elif self.path == "/api/convert":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                self._json(convert(self._body(), name))
            elif self.path == "/api/docx":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, method, pages = pdf_to_docx(self._body())
                self._send(200, out, DOCX_MIME, result_headers(f"{output_stem(name)}.docx", method, pages))
            elif self.path == "/api/jpeg":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, mime, pages = pdf_to_jpegs(self._body(), name, self.headers.get("X-Dpi", "150"))
                filename = f"{output_stem(name)}.jpg" if mime == "image/jpeg" else f"{output_stem(name)}_jpeg.zip"
                self._send(200, out, mime, result_headers(filename, pages=pages))
            elif self.path == "/api/pptx":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, slides = pdf_to_pptx(self._body())
                self._send(200, out, PPTX_MIME, result_headers(
                    f"{output_stem(name)}.pptx", "One slide per PDF page; extracted text is in speaker notes", slides))
            elif self.path == "/api/png":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, mime, pages = pdf_to_pngs(self._body(), name, self.headers.get("X-Dpi", "150"))
                filename = f"{output_stem(name)}.png" if mime == "image/png" else f"{output_stem(name)}_png.zip"
                self._send(200, out, mime, result_headers(filename, pages=pages))
            elif self.path == "/api/text":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, method, pages = pdf_to_text(self._body())
                self._send(200, out, "text/plain; charset=utf-8", result_headers(f"{output_stem(name)}.txt", method, pages))
            elif self.path == "/api/csv":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, method, _rows = pdf_to_csv(self._body(), name)
                self._send(200, out, "text/csv; charset=utf-8", result_headers(f"{output_stem(name)}.csv", method))
            elif self.path == "/api/html":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, method, pages = pdf_to_html(self._body(), name)
                self._send(200, out, "text/html; charset=utf-8", result_headers(f"{output_stem(name)}.html", method, pages))
            elif self.path == "/api/markdown":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, method, pages = pdf_to_markdown(self._body(), name)
                self._send(200, out, "text/markdown; charset=utf-8", result_headers(f"{output_stem(name)}.md", method, pages))
            elif self.path == "/api/images-to-pdf":
                out, pages = images_to_pdf(multipart_files(self._body(), self.headers.get("Content-Type", "")))
                self._send(200, out, PDF_MIME, result_headers("images.pdf", "Images combined in the selected order", pages))
            elif self.path == "/api/docx-to-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.docx"))
                need_docx(name)
                out = docx_to_pdf(self._body())
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}.pdf", "Text formatting, lists, tables and pictures; headers and exact layout are not kept"))
            elif self.path == "/api/xlsx-to-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.xlsx"))
                need_xlsx(name)
                out = xlsx_to_pdf(self._body())
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}.pdf", "Workbook values with clean, printable tables"))
            elif self.path == "/api/merge-pdf":
                out, pages = merge_pdfs(multipart_files(self._body(), self.headers.get("Content-Type", "")))
                self._send(200, out, PDF_MIME, result_headers("merged.pdf", "PDFs merged in the selected order", pages))
            elif self.path == "/api/extract-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = extract_pdf_pages(self._body(), unquote(self.headers.get("X-Pages", "")))
                self._send(200, out, PDF_MIME, result_headers(f"{output_stem(name)}_pages.pdf", pages=pages))
            elif self.path == "/api/rotate-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = rotate_pdf(self._body(), self.headers.get("X-Rotation", "90"))
                self._send(200, out, PDF_MIME, result_headers(f"{output_stem(name)}_rotated.pdf", pages=pages))
            elif self.path == "/api/tiff":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, mime, pages = pdf_to_tiffs(self._body(), name, self.headers.get("X-Dpi", "150"))
                self._send(200, out, mime, result_headers(f"{output_stem(name)}.tiff", pages=pages))
            elif self.path == "/api/bmp":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, mime, pages = pdf_to_bmps(self._body(), name, self.headers.get("X-Dpi", "150"))
                filename = f"{output_stem(name)}.bmp" if mime == "image/bmp" else f"{output_stem(name)}_bmp.zip"
                self._send(200, out, mime, result_headers(filename, pages=pages))
            elif self.path == "/api/pdf-to-json":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = pdf_to_json(self._body(), name)
                self._send(200, out, "application/json; charset=utf-8", result_headers(
                    f"{output_stem(name)}.json", "Structured page text, dimensions, metadata, and tables", pages))
            elif self.path == "/api/text-to-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.txt"))
                need_extension(name, (".txt", ".text"), "plain text .txt")
                out = text_to_pdf(self._body(), name)
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}.pdf", "Plain text rendered with Unicode-aware fonts"))
            elif self.path == "/api/markdown-to-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.md"))
                need_extension(name, (".md", ".markdown"), "Markdown .md")
                out = markdown_to_pdf(self._body(), name)
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}.pdf", "Markdown headings, lists, tables, and code rendered to PDF"))
            elif self.path == "/api/html-to-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.html"))
                need_extension(name, (".html", ".htm"), "HTML")
                out = html_to_pdf(self._body(), name)
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}.pdf", "Rendered offline; remote and local file resources are blocked"))
            elif self.path == "/api/split-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = split_pdf(self._body(), name)
                self._send(200, out, "application/zip", result_headers(
                    f"{output_stem(name)}_split.zip", "One PDF per page", pages))
            elif self.path == "/api/compress-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                source = self._body()
                target = parse_target(self.headers.get("X-Target", ""))
                if target:
                    out, pages, note = compress_pdf_to(source, target)
                else:
                    out, pages = compress_pdf(source, self.headers.get("X-Level", "recommended"))
                    note = size_change(len(source), len(out))
                self._send(200, out, PDF_MIME, result_headers(f"{output_stem(name)}_compressed.pdf", note, pages))
            elif self.path == "/api/watermark-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = watermark_pdf(
                    self._body(), self.headers.get("X-Watermark", ""),
                    self.headers.get("X-Opacity", "0.15"), self.headers.get("X-Watermark-Size", "medium"),
                )
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}_watermarked.pdf", "Diagonal watermark added to every page", pages))
            elif self.path == "/api/page-numbers-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = number_pdf_pages(
                    self._body(), self.headers.get("X-Position", "center"), self.headers.get("X-Start", "1"),
                )
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}_numbered.pdf", "Page numbers added to every page", pages))
            elif self.path == "/api/delete-pdf-pages":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = delete_pdf_pages(self._body(), unquote(self.headers.get("X-Pages", "")))
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}_pages-removed.pdf", "Selected pages removed", pages))
            elif self.path == "/api/reorder-pdf":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, pages = reorder_pdf_pages(self._body(), self.headers.get("X-Pages", ""))
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}_reordered.pdf", "Pages reordered", pages))
            elif self.path.startswith("/api/jobs/") and self.path.endswith("/cancel"):
                cancel_job(self.path.split("/")[3])
                self._json({"cancelled": True})
            elif self.path in MEDIA_ROUTES:
                several, function, options = MEDIA_ROUTES[self.path]
                arguments = {key: unquote(self.headers.get(header, default)) for key, (header, default) in options.items()}
                if not several:  # video and audio
                    self._start_media_job(function, arguments)
                    return
                out, mime, filename, method = function(
                    multipart_files(self._body(), self.headers.get("Content-Type", "")), **arguments)
                self._send(200, out, mime, result_headers(filename, method))
            elif self.path == "/api/image-convert":
                files = multipart_files(self._body(), self.headers.get("Content-Type", ""))
                out, mime, count = convert_images(
                    files, self.headers.get("X-Image-Format", "png"), self.headers.get("X-Quality", "85"),
                )
                image_format = self.headers.get("X-Image-Format", "png").lower()
                extension = "jpg" if image_format == "jpeg" else image_format
                filename = f"{output_stem(files[0][0])}.{extension}" if count == 1 else f"{output_stem(files[0][0])}_{extension}.zip"
                self._send(200, out, mime, result_headers(filename, f"Images converted to {extension.upper()}"))
            elif self.path == "/api/docx-to-text":
                name = safe_filename(self.headers.get("X-Filename", "upload.docx"))
                need_docx(name)
                out = docx_to_text(self._body())
                self._send(200, out, "text/plain; charset=utf-8", result_headers(
                    f"{output_stem(name)}.txt", "Paragraphs and tables exported in document order"))
            elif self.path == "/api/docx-to-html":
                name = safe_filename(self.headers.get("X-Filename", "upload.docx"))
                need_docx(name)
                out = docx_to_html(self._body(), name)
                self._send(200, out, "text/html; charset=utf-8", result_headers(
                    f"{output_stem(name)}.html", "Paragraphs and tables exported as standalone HTML"))
            elif self.path == "/api/xlsx-to-csv":
                name = safe_filename(self.headers.get("X-Filename", "upload.xlsx"))
                need_xlsx(name)
                out, mime, rows = xlsx_to_csv(self._body(), name)
                filename = f"{output_stem(name)}.csv" if mime == "text/csv" else f"{output_stem(name)}_csv.zip"
                ctype = "text/csv; charset=utf-8" if mime == "text/csv" else mime
                self._send(200, out, ctype, result_headers(
                    filename, "Worksheet values exported as UTF-8 CSV with formula-like text neutralized", rows=rows))
            elif self.path == "/api/xlsx-to-json":
                name = safe_filename(self.headers.get("X-Filename", "upload.xlsx"))
                need_xlsx(name)
                out, rows = xlsx_to_json(self._body(), name)
                self._send(200, out, "application/json; charset=utf-8", result_headers(
                    f"{output_stem(name)}.json", "All worksheets exported as structured JSON", rows=rows))
            elif self.path == "/api/csv-to-xlsx":
                name = safe_filename(self.headers.get("X-Filename", "upload.csv"))
                need_extension(name, (".csv",), "CSV")
                out, rows = csv_to_xlsx(self._body())
                self._send(200, out, XLSX_MIME, result_headers(
                    f"{output_stem(name)}.xlsx", "CSV imported with formula-like text kept safe", rows=rows))
            elif self.path == "/api/json-to-csv":
                name = safe_filename(self.headers.get("X-Filename", "upload.json"))
                need_extension(name, (".json",), "JSON")
                out, rows = json_to_csv(self._body())
                self._send(200, out, "text/csv; charset=utf-8", result_headers(
                    f"{output_stem(name)}.csv", "JSON objects exported as UTF-8 CSV", rows=rows))
            elif self.path == "/api/ai":
                name = safe_filename(self.headers.get("X-Filename", "upload.pdf"))
                self._json(ai_reread(unquote(self.headers.get("X-Model", "")), self._body(), name))
            elif self.path == "/api/xlsx":
                data = json.loads(self._body())
                self._send(200, build_xlsx(data["columns"], data["rows"], set(data["date_cols"])), XLSX_MIME)
            else:
                self._send(404, b"not found", "text/plain")
        except RequestError as error:
            self._json({"error": str(error)}, error.status)
        except Exception as error:
            self._json({"error": friendly_error(error)}, 400)


def close_splash():
    """Dismiss the startup splash screen, when the packaged build has one."""
    try:
        import pyi_splash
    except ImportError:
        return
    with contextlib.suppress(Exception):
        pyi_splash.close()


def main():
    try:
        import pdfplumber, openpyxl  # noqa
    except ImportError:
        sys.exit("Missing packages. Run:  pip install -r requirements.txt")
    url = f"http://{HOST}:{PORT}"
    try:
        srv = AppServer((HOST, PORT), Handler)  # 127.0.0.1 unless QILVESTOIR_HOST says otherwise
    except OSError:  # already running: just open the existing page
        print(f"Already running at {url}; opening it.")
        close_splash()
        if os.environ.get("QILVESTOIR_NO_BROWSER") != "1":
            webbrowser.open(url)
        return
    load_jobs()  # only after the port is ours, so a second launch cannot delete a live one's files
    start_job_cleaner()
    print(f"Lamp lit. Qilvestoir is running at {url}  (Ctrl+C to stop)")
    if os.environ.get("QILVESTOIR_NO_BROWSER") != "1":
        def open_page():
            close_splash()
            webbrowser.open(url)
        threading.Timer(0.8, open_page).start()
    else:
        close_splash()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        cancel_active_jobs()
        srv.stop()
        srv.server_close()
    print("Lamp out. Video and audio fair copies are kept for two days.")


class SavedConnection:
    """Stands in for the socket while a worker reads an upload from disk."""

    def gettimeout(self):
        return None

    def settimeout(self, seconds):
        pass


def answer_saved_upload(path, headers, source, answer):
    """Runs in the worker process: handle one saved POST, writing the whole HTTP answer to a file."""
    with contextlib.suppress(OSError), open("/proc/self/oom_score_adj", "w") as score:
        score.write("1000")  # when memory runs out, stop this process and not the server
    handler = Handler.__new__(Handler)
    handler.path, handler.command, handler.requestline = path, "POST", f"POST {path}"
    handler.request_version, handler.client_address = Handler.protocol_version, ("", 0)
    handler.headers = Message()
    for name, value in headers:
        handler.headers[name] = value
    handler.connection = SavedConnection()
    with open(source, "rb") as handler.rfile, open(answer, "wb") as handler.wfile:
        handler._post()


CONVERSION_WORKER = answer_saved_upload

if __name__ == "__main__":
    main()
