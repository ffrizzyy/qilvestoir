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
    Convert Word, Excel, CSV, JSON, video, audio, and image formats locally.
    Video and audio need the FFmpeg binary bundled by imageio-ffmpeg.

HOW PDF -> EXCEL WORKS (tries in this order)
    1. PDF has ruled tables      -> read them directly (fast, most accurate)
    2. PDF has text but no lines -> rebuild columns from word positions
    3. Scan / photo              -> OCR (rapidocr), then rebuild columns from positions
    + Dates are detected and turned into real Excel dates.
    + Optional button: re-read with a local AI model (Ollama) for hard cases.
    + You can edit every cell in the preview before downloading.
"""
import base64, csv, html, io, json, math, os, re, secrets, shutil, subprocess, sys, tempfile, threading, time, urllib.request, webbrowser, zipfile
from collections import Counter
from datetime import date, datetime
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
MAX_UPLOAD_BYTES = 200 * 1024 * 1024
MAX_MEDIA_BYTES = 10 * 1024 * 1024 * 1024  # video and audio are streamed through disk, never held in memory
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
    if "multipart/form-data" not in (content_type or ""):
        raise RuntimeError("Upload files using multipart form data.")
    message = BytesParser(policy=email_policy).parsebytes(
        ("Content-Type: " + content_type + "\r\nMIME-Version: 1.0\r\n\r\n").encode() + body
    )
    if not message.is_multipart():
        raise RuntimeError("The upload could not be read.")
    files = []
    for part in message.iter_parts():
        if part.get_content_disposition() == "form-data" and part.get_filename():
            files.append((safe_filename(part.get_filename()), part.get_payload(decode=True) or b""))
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
        "avif": ("AVIF", "avif", "image/avif"),
    }
    image_format = str(image_format or "png").lower()
    if image_format == "jpg":
        image_format = "jpeg"
    if image_format not in formats:
        raise RuntimeError("Choose PNG, JPEG, WebP, AVIF, BMP, or TIFF output.")
    pillow_format, extension, mime = formats[image_format]
    quality = min(max(int(quality), 30), 100)

    def prepare(frame):
        """One source frame -> (image ready for the target format, save options)."""
        image = ImageOps.exif_transpose(frame)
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

    if level not in COMPRESS_LEVELS:
        raise RuntimeError("Compression level must be light, recommended, or strong.")
    dpi, quality = COMPRESS_LEVELS[level]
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


def size_change(before, after):
    def label(size):
        return f"{size / 1048576:.1f} MB" if size >= 1048576 else f"{size / 1024:.1f} KB"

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


def encode(source, target, arguments, input_arguments, job=None):
    seconds = expected_seconds(source, list(input_arguments))
    limit = max(MEDIA_MIN_LIMIT_SECONDS, (seconds or 0) * 10)
    command = ffmpeg_command("-loglevel", "error", "-nostats", "-progress", "pipe:1", *input_arguments,
                             "-i", str(source), *arguments, "-map_metadata", "-1", str(target))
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


def compress_video(data, filename, level="recommended"):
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
        job = JOBS.pop(job_id, None)
    if job is not None:
        shutil.rmtree(job["folder"], ignore_errors=True)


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
        raise RequestError("Video and audio uploads are limited to 10 GB.", 413)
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


def compress_images(files, level="recommended"):
    from PIL import Image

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


def strip_image_metadata(files):
    out, mime, name = bundle_images(edit_images(files, lambda image, _kind: (image, {}), 95), "clean")
    return out, mime, name, "Location, camera and other metadata removed"


MEDIA_ROUTES = {  # path -> (takes several files, function, {argument: (header, default)})
    "/api/video-convert": (False, convert_video, {"extension": ("X-Format", "mp4")}),
    "/api/video-compress": (False, compress_video, {"level": ("X-Level", "recommended")}),
    "/api/video-gif": (False, video_to_gif, {"start": ("X-Start", ""), "length": ("X-Length", "5"),
                                             "width": ("X-Width", "480"), "fps": ("X-Fps", "10")}),
    "/api/video-trim": (False, trim_video, {"start": ("X-Start", ""), "end": ("X-End", "")}),
    "/api/video-mute": (False, mute_video, {}),
    "/api/audio-convert": (False, convert_audio, {"extension": ("X-Format", "mp3"), "bitrate": ("X-Bitrate", "192")}),
    "/api/audio-trim": (False, trim_audio, {"start": ("X-Start", ""), "end": ("X-End", "")}),
    "/api/image-resize": (True, resize_images, {"width": ("X-Width", ""), "height": ("X-Height", "")}),
    "/api/image-compress": (True, compress_images, {"level": ("X-Level", "recommended")}),
    "/api/image-strip": (True, strip_image_metadata, {}),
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
<link rel="icon" href="data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyNDAgMjQwIiB3aWR0aD0iMzIiIGhlaWdodD0iMzIiIHJvbGU9ImltZyIgYXJpYS1sYWJlbD0iUWlsdmVzdG9pciBmYXZpY29uIj48dGl0bGU+UWlsdmVzdG9pcjwvdGl0bGU+PHJlY3Qgd2lkdGg9IjI0MCIgaGVpZ2h0PSIyNDAiIHJ4PSI1NCIgZmlsbD0iIzFCMjU0MCIvPjxnIHRyYW5zZm9ybT0idHJhbnNsYXRlKC0yLDgpIj48Y2lyY2xlIGN4PSIxMjAiIGN5PSIxMTIiIHI9IjUyIiBmaWxsPSJub25lIiBzdHJva2U9IiNGNEVERTEiIHN0cm9rZS13aWR0aD0iMjQiLz48cGF0aCBkPSJNMTMwLjMgMTIyLjMgTDE1MS41IDEyMy43IEwxODQgMTc2IEwxMzEuNyAxNDMuNSBaIiBmaWxsPSIjQzlBMTVGIiBzdHJva2U9IiMxQjI1NDAiIHN0cm9rZS13aWR0aD0iNiIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPjwvZz48L3N2Zz4K">
<title>Qilvestoir — Same words. New clothes.</title>
<style>
:root{
  --logo-ink:#1b2540;--logo-wine:#8c2f39;--logo-gold:#b08d57;--logo-sand:#d9cdb5;
  --bg:#f4ede0;--surface:#fffcf5;--surface-2:#f7f0e4;--text:#1b2540;--muted:#716b61;
  --line:rgba(27,37,64,.12);--line-strong:rgba(27,37,64,.24);--accent:#b08d57;--accent-ink:#7c5f33;--accent-soft:#f1e7d5;
  --danger:#8c2f39;--danger-soft:#f8e7e7;--success:#3f6b4f;--success-soft:#e9f1ea;
  --mesh:radial-gradient(circle at 15% 0%,#b08d57,transparent 65%),radial-gradient(circle at 100% 100%,#8c2f39,transparent 70%),radial-gradient(circle at 0% 100%,#1b2540,transparent 65%),radial-gradient(circle at 100% 0%,#d9cdb5,transparent 65%),#8c2f39;
  --stripe:linear-gradient(90deg,#1b2540,#8c2f39 32%,#b08d57 66%,#d9cdb5);
  --primary:#8c2f39;--primary-text:#fffcf5;
  --headline:linear-gradient(100deg,#1b2540,#8c2f39 45%,#b08d57 82%);
  --shadow:0 1px 2px rgba(27,37,64,.05),0 10px 30px rgba(27,37,64,.08);
  --shadow-lift:0 2px 4px rgba(27,37,64,.06),0 16px 36px rgba(27,37,64,.14);
  --ease-out:cubic-bezier(.23,1,.32,1);--theme-duration:180ms;
  --display:Georgia,"Times New Roman",serif;
  --mono:"JetBrains Mono",ui-monospace,SFMono-Regular,Consolas,monospace
}
html[data-theme="dark"]{
  --bg:#1b2540;--surface:#222f4d;--surface-2:#273657;--text:#f4ede0;--muted:#b8b0a2;
  --line:rgba(244,237,224,.13);--line-strong:rgba(244,237,224,.26);--accent:#c9a15f;--accent-ink:#e3c184;--accent-soft:rgba(201,161,95,.13);
  --danger:#e38b93;--danger-soft:rgba(140,47,57,.22);--success:#9fc4a9;--success-soft:rgba(63,107,79,.26);
  --primary:#8c2f39;--primary-text:#f4ede0;
  --headline:linear-gradient(100deg,#e3c184,#c9a15f 45%,#e38b93);
  --shadow:0 1px 2px rgba(0,0,0,.25),0 10px 30px rgba(0,0,0,.25);
  --shadow-lift:0 2px 4px rgba(0,0,0,.3),0 18px 40px rgba(0,0,0,.42)
}
/* One slice of the Qilvestoir palette per tool group. */
[data-group="from-pdf"]{--g1:#8c2f39;--g2:#a8484f;--on-g:#fffcf5;--g-ink:#8c2f39}
[data-group="create-pdf"]{--g1:#1b2540;--g2:#3a4a76;--on-g:#fffcf5;--g-ink:#1b2540}
[data-group="tools"]{--g1:#b08d57;--g2:#8a6a3c;--on-g:#fffcf5;--g-ink:#7c5f33}
[data-group="convert"]{--g1:#716b61;--g2:#9a8a74;--on-g:#fffcf5;--g-ink:#5c564d}
[data-group="video"]{--g1:#3b2f4a;--g2:#5c3a4e;--on-g:#fffcf5;--g-ink:#4a3a56}
[data-group="audio"]{--g1:#8c2f39;--g2:#b08d57;--on-g:#fffcf5;--g-ink:#8c2f39}
[data-group="image"]{--g1:#4a5d6b;--g2:#1b2540;--on-g:#fffcf5;--g-ink:#40525f}
html[data-theme="dark"] [data-group="from-pdf"]{--g-ink:#e38b93}
html[data-theme="dark"] [data-group="create-pdf"]{--g-ink:#a9b8e0}
html[data-theme="dark"] [data-group="tools"]{--g-ink:#e3c184}
html[data-theme="dark"] [data-group="convert"]{--g-ink:#cdbfa9}
html[data-theme="dark"] [data-group="video"]{--g-ink:#c9a8be}
html[data-theme="dark"] [data-group="audio"]{--g-ink:#e3c184}
html[data-theme="dark"] [data-group="image"]{--g-ink:#a8bccb}

*{box-sizing:border-box}
[hidden]{display:none!important}
html{min-width:320px;background:var(--bg)}
body{margin:0;min-height:100vh;color:var(--text);background:radial-gradient(circle at 8% 0%,rgba(176,141,87,.10),transparent 34rem),radial-gradient(circle at 94% 100%,rgba(140,47,57,.06),transparent 32rem),var(--bg);font:15px/1.5 Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",system-ui,sans-serif}
button,input,select{font:inherit;color:inherit}
button,a{-webkit-tap-highlight-color:transparent;touch-action:manipulation}
button{cursor:pointer}
button:disabled{cursor:default;opacity:.45}
button:not(:disabled),a{transition:transform 160ms var(--ease-out),background-color 160ms ease,border-color 160ms ease,box-shadow 160ms ease,color 160ms ease}
button:not(:disabled):active,a:active{transform:scale(.98)}
:focus-visible{outline:3px solid var(--accent);outline-offset:3px}
h1,h2,h3,p{margin:0}
.svg-sprite{position:absolute;width:0;height:0;overflow:hidden}
.icon{width:20px;height:20px;display:block;flex:none;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
.badge{display:grid;place-items:center;flex:none;width:40px;height:40px;border-radius:12px;background:linear-gradient(135deg,var(--g1),var(--g2));color:var(--on-g);box-shadow:inset 0 1px 0 rgba(255,255,255,.22)}

/* Top bar */
.topbar{position:sticky;top:0;z-index:20;background:color-mix(in srgb,var(--bg) 86%,transparent);backdrop-filter:blur(18px) saturate(160%);border-bottom:1px solid var(--line)}
.topbar::before{content:"";display:block;height:3px;background:var(--stripe)}
.topbar-inner{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,440px) minmax(0,1fr);align-items:center;gap:18px;max-width:1240px;margin:0 auto;padding:11px 24px}
.brand{display:flex;align-items:center;gap:12px;justify-self:start;min-width:0;color:inherit;text-decoration:none}
.brand-mark{position:relative;display:grid;place-items:center;width:42px;height:42px;flex:none}
.brand-svg{display:block;grid-area:1/1;width:42px;height:42px;transition:opacity var(--theme-duration) var(--ease-out),transform var(--theme-duration) var(--ease-out)}
.brand-svg-dark{opacity:0;transform:scale(.96)}
html[data-theme="dark"] .brand-svg-light{opacity:0;transform:scale(.96)}
html[data-theme="dark"] .brand-svg-dark{opacity:1;transform:scale(1)}
.brand-name{display:block;font:600 21px/1.15 Georgia,"Times New Roman",serif;letter-spacing:.025em}
.brand-tagline{display:block;margin-top:2px;color:var(--muted);font:italic 11.5px/1.3 Georgia,"Times New Roman",serif;white-space:nowrap}
.search{position:relative;min-width:0}
.search .icon{position:absolute;left:14px;top:50%;width:17px;height:17px;transform:translateY(-50%);color:var(--muted);pointer-events:none}
.tool-search{width:100%;height:42px;padding:8px 42px;border:1px solid var(--line);border-radius:999px;background:var(--surface);color:var(--text);font-size:13.5px}
.tool-search::placeholder{color:var(--muted)}
.search kbd{position:absolute;right:12px;top:50%;transform:translateY(-50%);padding:1px 7px;border:1px solid var(--line);border-radius:6px;color:var(--muted);font:11px/1.5 var(--mono);pointer-events:none}
.topbar-actions{display:flex;align-items:center;justify-content:flex-end;gap:8px;justify-self:end}
.privacy-pill{display:flex;align-items:center;gap:7px;height:38px;padding:0 13px;border-radius:999px;background:var(--accent-soft);color:var(--accent-ink);font-size:12px;font-weight:650;white-space:nowrap}
.privacy-pill .icon{width:15px;height:15px}
.icon-button{display:grid;place-items:center;flex:none;width:34px;height:34px;padding:0;border:0;border-radius:10px;background:transparent;color:var(--muted)}
.icon-button .icon{width:17px;height:17px}
.icon-button.danger{color:var(--danger)}
.theme-toggle,.quit-toggle{width:38px;height:38px;border:1px solid var(--line);border-radius:999px;background:var(--surface)}
.theme-toggle .icon{grid-area:1/1;transition:opacity var(--theme-duration) var(--ease-out),transform var(--theme-duration) var(--ease-out)}
.theme-toggle .sun{opacity:0;transform:rotate(-24deg) scale(.82)}
html[data-theme="dark"] .theme-toggle .moon{opacity:0;transform:rotate(24deg) scale(.82)}
html[data-theme="dark"] .theme-toggle .sun{opacity:1;transform:none}

.page{max-width:1240px;margin:0 auto;padding:0 24px 56px}

/* Home */
.hero{display:flex;align-items:center;justify-content:space-between;gap:32px;padding:44px 4px 30px}
.hero h1{font:600 clamp(28px,4.4vw,46px)/1.12 var(--display);letter-spacing:-.025em}
.hero h1 span{display:block;padding-bottom:.06em;background:var(--headline);-webkit-background-clip:text;background-clip:text;color:transparent;-webkit-text-fill-color:transparent}
.hero p{margin-top:12px;color:var(--muted);font-size:15px}
.hero p b{color:var(--text);font-weight:650}
.hero-art{position:relative;flex:none;width:148px;height:148px;border-radius:50%;background:var(--mesh);box-shadow:0 20px 54px color-mix(in srgb,var(--logo-wine) 34%,transparent);color:#fff}
.hero-art .icon{width:100%;height:100%;stroke-width:1.7}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:22px}
.filter{display:inline-flex;align-items:center;gap:8px;min-height:38px;padding:7px 15px;border:1px solid var(--line);border-radius:999px;background:var(--surface);color:var(--text);font-size:13px;font-weight:600}
.filter i{width:9px;height:9px;border-radius:50%;background:linear-gradient(135deg,var(--g1),var(--g2))}
.filter[data-filter="all"] i{background:var(--mesh)}
.filter[aria-pressed="true"]{border-color:var(--text);background:var(--text);color:var(--bg)}
.groups{display:grid;gap:20px}
.group{position:relative;overflow:hidden;padding:24px;border:1px solid var(--line);border-radius:24px;background:var(--surface);box-shadow:var(--shadow)}
.group::before{content:"";position:absolute;inset:0 0 auto;height:110px;background:linear-gradient(180deg,color-mix(in srgb,var(--g1) 11%,transparent),transparent);pointer-events:none}
.group-head{position:relative;display:flex;align-items:center;gap:12px;margin-bottom:16px}
.group-head h2{font:600 18px/1.3 var(--display);letter-spacing:-.01em}
.tool-grid{position:relative;display:grid;grid-template-columns:repeat(auto-fill,minmax(112px,1fr));gap:10px}
.tool-card{display:flex;flex-direction:column;align-items:center;gap:10px;min-width:0;padding:16px 8px 13px;border:1px solid var(--line);border-radius:16px;background:var(--surface);color:var(--text);font-size:12.5px;font-weight:600;line-height:1.3;text-align:center;text-decoration:none}
.tool-card .badge{width:46px;height:46px;border-radius:14px}
.tool-card .badge .icon{width:23px;height:23px}
.empty{padding:48px 20px;border:1px dashed var(--line-strong);border-radius:20px;color:var(--muted);text-align:center}

/* Tool view */
.tool-view{display:grid;grid-template-columns:232px minmax(0,1fr);align-items:start;gap:20px;padding-top:22px}
.rail{position:sticky;top:92px;display:flex;flex-direction:column;gap:12px;max-height:calc(100vh - 114px)}
.back{display:inline-flex;align-items:center;gap:9px;min-height:40px;padding:8px 14px;border:1px solid var(--line);border-radius:12px;background:var(--surface);color:var(--text);font-size:13px;font-weight:620;text-decoration:none}
.back .icon{width:17px;height:17px}
.rail-box{min-height:0;overflow:auto;padding:10px;border:1px solid var(--line);border-radius:18px;background:var(--surface);scrollbar-width:thin}
.rail-title{padding:3px 8px 9px;color:var(--g-ink);font-size:10.5px;font-weight:750;letter-spacing:.11em;text-transform:uppercase}
.rail-list{display:grid;gap:2px}
.rail-link{display:flex;align-items:center;gap:10px;min-width:0;padding:7px 8px;border-radius:11px;color:var(--text);font-size:12.5px;font-weight:550;text-decoration:none;white-space:nowrap}
.rail-link .badge{width:28px;height:28px;border-radius:9px;background:color-mix(in srgb,var(--g1) 15%,transparent);color:var(--g-ink);box-shadow:none}
.rail-link .badge .icon{width:16px;height:16px}
.rail-link[aria-current="true"]{background:color-mix(in srgb,var(--g1) 13%,transparent);font-weight:700}
.rail-link[aria-current="true"] .badge{background:linear-gradient(135deg,var(--g1),var(--g2));color:var(--on-g)}
.workspace{min-width:0}
.workspace-card{overflow:hidden;border:1px solid var(--line);border-radius:24px;background:var(--surface);box-shadow:var(--shadow)}
.workspace-header{display:flex;align-items:center;gap:18px;padding:26px 30px;border-bottom:1px solid var(--line);background:linear-gradient(110deg,color-mix(in srgb,var(--g1) 20%,transparent),color-mix(in srgb,var(--g2) 8%,transparent) 55%,transparent)}
.workspace-header .badge{width:60px;height:60px;border-radius:18px;box-shadow:0 10px 24px color-mix(in srgb,var(--g1) 32%,transparent)}
.workspace-header .badge .icon{width:30px;height:30px}
.workspace-header h1{font:600 clamp(23px,3vw,30px)/1.2 var(--display);letter-spacing:-.02em}
#toolTitle:focus{outline:none}
.workspace-body{padding:26px 30px 30px}
.dropzone{padding:44px 20px 32px;border:2px dashed color-mix(in srgb,var(--g1) 55%,var(--line-strong));border-radius:20px;background:color-mix(in srgb,var(--g1) 4%,transparent);text-align:center;cursor:pointer;transition:border-color 180ms ease,background-color 180ms ease,transform 180ms var(--ease-out)}
.dropzone.over{border-style:solid;border-color:var(--accent);background:color-mix(in srgb,var(--g1) 15%,transparent);transform:scale(1.006)}
.drop-icon{display:grid;place-items:center;width:62px;height:62px;margin:0 auto 14px;border-radius:50%;background:var(--mesh);color:#fff;box-shadow:0 12px 28px color-mix(in srgb,var(--logo-wine) 30%,transparent)}
.drop-icon .icon{width:28px;height:28px;stroke-width:2}
.dropzone h2{margin-bottom:14px;font:600 18px/1.3 var(--display)}
.drop-formats{display:flex;flex-wrap:wrap;justify-content:center;gap:5px;margin-top:16px}
.drop-formats span{padding:2px 8px;border:1px solid var(--line);border-radius:6px;background:var(--surface);color:var(--muted);font:10px/1.6 var(--mono)}
.primary,.secondary,.quiet{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:42px;padding:10px 18px;border:1px solid transparent;border-radius:12px;font-size:13px;font-weight:650;text-decoration:none}
.primary{background:var(--primary);color:var(--primary-text);box-shadow:0 8px 20px color-mix(in srgb,var(--accent) 26%,transparent);overflow-wrap:anywhere}
.secondary{border-color:var(--line-strong);background:var(--surface);color:var(--text)}
.quiet{background:transparent;color:var(--text)}
.primary .icon,.secondary .icon,.quiet .icon{width:17px;height:17px}
.file-list{display:grid;gap:8px;margin-top:14px}
.file-row{display:grid;grid-template-columns:36px minmax(0,1fr) auto;align-items:center;gap:11px;padding:10px 12px;border:1px solid var(--line);border-radius:14px;background:var(--surface-2)}
.file-row .badge{width:36px;height:36px;border-radius:11px}
.file-row .badge .icon{width:18px;height:18px}
.file-name{overflow:hidden;font:500 12.5px/1.4 var(--mono);white-space:nowrap;text-overflow:ellipsis}
.file-meta{margin-top:2px;color:var(--muted);font:10.5px/1.4 var(--mono)}
.file-actions{display:flex;gap:3px}
.tool-options{display:flex;flex-wrap:wrap;align-items:end;gap:14px;margin-top:16px;padding:16px;border:1px solid var(--line);border-radius:16px;background:var(--surface-2)}
.field{display:grid;gap:6px;flex:1 1 180px;max-width:300px}
.field label{color:var(--muted);font-size:11px;font-weight:650}
.field input,.field select{width:100%;min-height:40px;padding:9px 11px;border:1px solid var(--line);border-radius:10px;background:var(--surface);color:var(--text)}
.field input::placeholder{color:var(--muted)}
.field-help{width:100%;color:var(--muted);font-size:11px}
.action-row{display:flex;align-items:center;flex-wrap:wrap;gap:10px;margin-top:20px}
.selection-hint{color:var(--muted);font-size:11.5px}
.status{margin-top:16px;padding:12px 14px;border:1px solid var(--line);border-radius:12px;background:var(--surface-2);color:var(--muted);font-size:12.5px}
.status.error{border-color:color-mix(in srgb,var(--danger) 25%,transparent);background:var(--danger-soft);color:var(--danger)}
.status.success{border-color:color-mix(in srgb,var(--success) 24%,transparent);background:var(--success-soft);color:var(--success)}
.progress-card{margin-top:18px;padding:16px;border:1px solid var(--line);border-radius:15px;background:var(--surface-2)}
.progress-heading{font-size:12.5px;font-weight:620}
.results{margin-bottom:22px;padding:18px;border:1px solid var(--line);border-radius:20px;background:var(--surface);box-shadow:var(--shadow)}
.results h2{font:600 17px/1.3 var(--display)}
.results p{color:var(--muted);font-size:12px}
.result-row{grid-template-columns:minmax(0,1fr) auto}
.result-row .file-actions{align-items:center;gap:6px}
.result-row .secondary{min-height:34px;padding:6px 12px}
.progress-bar.measured{animation:none;transition:width 400ms linear}
.progress-track{height:6px;margin-top:12px;overflow:hidden;border-radius:999px;background:color-mix(in srgb,var(--text) 8%,transparent)}
.progress-bar{width:34%;height:100%;border-radius:inherit;background:var(--stripe);animation:indeterminate 1.15s linear infinite}
@keyframes indeterminate{from{transform:translateX(-110%)}to{transform:translateX(310%)}}
.result-card{margin-top:26px;padding-top:24px;border-top:1px solid var(--line)}
.result-top{display:flex;align-items:center;gap:13px}
.success-icon{display:grid;place-items:center;flex:none;width:44px;height:44px;border-radius:50%;background:var(--success-soft);color:var(--success)}
.success-icon .icon{width:22px;height:22px}
.result-top h2{font:600 18px/1.3 var(--display)}
.result-top p{margin-top:3px;color:var(--muted);font-size:12px}
.result-actions{display:flex;align-items:center;flex-wrap:wrap;gap:9px;margin-top:17px}
.note{margin-top:14px;padding:11px 13px;border-radius:12px;background:var(--accent-soft);color:var(--muted);font-size:12px;line-height:1.55}
.note ul{margin:6px 0 0;padding-left:18px}
.table-preview-head{display:flex;align-items:center;justify-content:space-between;gap:12px;margin:22px 0 9px;color:var(--muted);font-size:11px}
.table-preview-head strong{color:var(--text);font-size:12px;font-weight:650}
.wrap{overflow:auto;max-height:440px;border:1px solid var(--line);border-radius:14px;background:var(--surface)}
table{border-collapse:separate;border-spacing:0;width:100%;min-width:520px;font-size:12px}
th,td{min-width:96px;padding:9px 11px;border-right:1px solid var(--line);border-bottom:1px solid var(--line);vertical-align:top;background:var(--surface)}
th:first-child,td:first-child{position:sticky;left:0;z-index:2;min-width:34px;width:34px;text-align:center}
th{position:sticky;top:0;z-index:3;background:color-mix(in srgb,var(--logo-wine) 13%,var(--surface));font-weight:650;text-align:left}
th:first-child{z-index:4;background:color-mix(in srgb,var(--logo-wine) 20%,var(--surface))}
tr:last-child td{border-bottom:0}th:last-child,td:last-child{border-right:0}
tr.dt td{position:sticky;top:37px;z-index:1;background:var(--surface-2);color:var(--muted);font-size:10px;text-align:center}
tr.dt td:first-child{z-index:2}
td[contenteditable]:focus,th[contenteditable]:focus{outline:2px solid var(--accent);outline-offset:-2px;background:var(--accent-soft)}
td.x{color:var(--muted);cursor:pointer}
.ai-controls{display:flex;align-items:center;flex-wrap:wrap;gap:8px;margin-left:auto}
.ai-controls select{min-height:38px;max-width:210px;padding:7px 10px;border:1px solid var(--line);border-radius:10px;background:var(--surface);font-size:12px}
.ai-hint{color:var(--muted);font-size:10.5px}
.preview{display:block;max-width:100%;max-height:360px;margin-top:16px;border:1px solid var(--line);border-radius:14px;background:var(--surface)}
.closed-card{display:grid;place-content:center;justify-items:center;min-height:100vh;padding:24px;text-align:center}
.closed-card h1{font:600 34px/1.2 var(--display)}.closed-card p{margin-top:10px;color:var(--muted)}

@media(hover:hover) and (pointer:fine){
  .tool-card:hover{border-color:color-mix(in srgb,var(--g1) 70%,transparent);box-shadow:var(--shadow-lift);transform:translateY(-2px)}
  .filter:not([aria-pressed="true"]):hover,.back:hover,.secondary:hover{background:var(--surface-2);border-color:var(--line-strong)}
  .rail-link:hover{background:color-mix(in srgb,var(--text) 5%,transparent)}
  .icon-button:hover{background:color-mix(in srgb,var(--text) 7%,transparent);color:var(--text)}
  .icon-button.danger:hover{background:var(--danger-soft);color:var(--danger)}
  .primary:hover{filter:brightness(1.08)}
  .quiet:hover{background:var(--accent-soft)}
}
@supports not ((background-clip:text) or (-webkit-background-clip:text)){.hero h1 span{background:none;color:var(--accent-ink);-webkit-text-fill-color:currentColor}}
@media(forced-colors:active){.hero h1 span{background:none;color:CanvasText;-webkit-text-fill-color:CanvasText}}
@media(max-width:900px){
  .topbar-inner{grid-template-columns:minmax(0,1fr) auto;gap:10px 12px}
  .search{grid-column:1/-1;grid-row:2}
  .search kbd{display:none}
  .tool-view{grid-template-columns:minmax(0,1fr);gap:14px;padding-top:16px}
  .rail{position:static;max-height:none;min-width:0;gap:10px}
  .back{align-self:flex-start}
  .rail-box{padding:6px}
  .rail-title{display:none}
  .rail-list{display:flex;overflow-x:auto;gap:4px;padding:3px;scrollbar-width:thin}
  .rail-link{flex:none}
  .hero-art{width:104px;height:104px}
}
@media(max-width:640px){
  .topbar{position:static}
  .topbar-inner{padding:10px 14px}
  .page{padding:0 14px 36px}
  .hero{padding:26px 2px 20px}
  .hero-art{display:none}
  .filters{flex-wrap:nowrap;overflow-x:auto;scrollbar-width:none;margin:0 -14px 16px;padding:3px 14px}
  .filter{flex:none}
  .group{padding:17px 13px;border-radius:20px}
  .tool-grid{grid-template-columns:repeat(auto-fill,minmax(88px,1fr));gap:8px}
  .tool-card{padding:12px 4px 10px;font-size:11.5px}
  .workspace-card{border-radius:20px}
  .workspace-header{gap:13px;padding:18px 16px}
  .workspace-header .badge{width:46px;height:46px;border-radius:14px}
  .workspace-header .badge .icon{width:23px;height:23px}
  .workspace-body{padding:16px}
  .dropzone{padding:30px 14px 24px}
  .action-row .primary,.action-row .secondary{flex:1}
  .selection-hint{width:100%}
  .ai-controls{width:100%;margin-left:0}
  .table-preview-head{flex-direction:column;align-items:flex-start;gap:3px}
}
@media(max-width:420px){
  .brand-tagline{display:none}
  .brand-mark,.brand-svg{width:36px;height:36px}
  .topbar-actions{gap:6px}
  .theme-toggle,.quit-toggle,.privacy-pill{width:34px;height:34px}
  .privacy-pill{justify-content:center;padding:0}
  .privacy-pill strong{display:none}
}
@media(max-width:360px){
  .brand-mark,.brand-svg{width:32px;height:32px}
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
@media(prefers-contrast:more){.group,.tool-card,.workspace-card,.dropzone,.file-row,.status,.progress-card{border-color:var(--line-strong)}}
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
</svg>
<header class="topbar">
  <div class="topbar-inner">
    <a class="brand" href="#" aria-label="Qilvestoir home">
      <span class="brand-mark" aria-hidden="true">
        <svg class="brand-svg brand-svg-light" viewBox="0 0 240 240"><rect width="240" height="240" rx="54" fill="#F4EDE0" stroke="#D9CDB5"/><rect x="10" y="10" width="220" height="220" rx="44" fill="none" stroke="#B08D57" stroke-width="1.5" opacity=".7"/><g transform="translate(-2,8)"><circle cx="120" cy="112" r="52" fill="none" stroke="#1B2540" stroke-width="18"/><path d="M130.3 122.3 151.5 123.7 184 176 131.7 143.5Z" fill="#8C2F39" stroke="#F4EDE0" stroke-width="5" stroke-linejoin="round"/><line x1="151" y1="143" x2="180" y2="172" stroke="#F4EDE0" stroke-width="2.5" stroke-linecap="round"/><circle cx="151" cy="143" r="4.5" fill="#F4EDE0"/></g></svg>
        <svg class="brand-svg brand-svg-dark" viewBox="0 0 240 240"><rect width="240" height="240" rx="54" fill="#1B2540"/><rect x="10" y="10" width="220" height="220" rx="44" fill="none" stroke="#B08D57" stroke-width="1.5" opacity=".6"/><g transform="translate(-2,8)"><circle cx="120" cy="112" r="52" fill="none" stroke="#F4EDE0" stroke-width="18"/><path d="M130.3 122.3 151.5 123.7 184 176 131.7 143.5Z" fill="#C9A15F" stroke="#1B2540" stroke-width="5" stroke-linejoin="round"/><line x1="151" y1="143" x2="180" y2="172" stroke="#1B2540" stroke-width="2.5" stroke-linecap="round"/><circle cx="151" cy="143" r="4.5" fill="#1B2540"/></g></svg>
      </span>
      <span><span class="brand-name">Qilvestoir</span><span class="brand-tagline">Same words. New clothes.</span></span>
    </a>
    <div class="search">
      <svg class="icon" aria-hidden="true"><use href="#i-search"></use></svg>
      <input class="tool-search" id="toolSearch" type="search" placeholder="Search tools" aria-label="Find a conversion tool" autocomplete="off">
      <kbd aria-hidden="true">/</kbd>
    </div>
    <div class="topbar-actions">
      <div class="privacy-pill" aria-label="Private: converted on this device; results are deleted after two days"><svg class="icon" aria-hidden="true"><use href="#i-lock"></use></svg><strong>Private</strong></div>
      <button type="button" class="icon-button theme-toggle" id="themeToggle" aria-label="Switch to dark mode" title="Switch to dark mode"><svg class="icon moon" aria-hidden="true"><use href="#i-moon"></use></svg><svg class="icon sun" aria-hidden="true"><use href="#i-sun"></use></svg></button>
      <button type="button" class="icon-button quit-toggle" id="quitButton" aria-label="Quit Qilvestoir" title="Quit Qilvestoir"><svg class="icon" aria-hidden="true"><use href="#i-power"></use></svg></button>
    </div>
  </div>
</header>
<div class="page">
  <main id="home">
    <section class="hero">
      <div>
        <h1>Every file in.<span>New clothes out.</span></h1>
        <p><b id="toolCount">46</b> offline tools</p>
      </div>
      <div class="hero-art" aria-hidden="true"><svg class="icon" viewBox="0 0 32 32"><path d="M8 11.5h15m-4-4 4 4-4 4M24 20.5H9m4-4-4 4 4 4"/></svg></div>
    </section>
    <section class="results" id="results" aria-labelledby="resultsTitle" hidden>
      <h2 id="resultsTitle">Your results</h2>
      <p>Kept on this device for 2 days, then deleted.</p>
      <div class="file-list" id="resultList"></div>
    </section>
    <div class="filters" id="filters" role="group" aria-label="Filter tools by group"></div>
    <nav class="groups" id="toolNav" aria-label="Conversion tools"></nav>
    <p class="empty" id="noResults" role="status" hidden>No tool matches that search.</p>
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
          <div class="dropzone" id="dropzone">
            <div class="drop-icon" aria-hidden="true"><svg class="icon"><use href="#i-upload"></use></svg></div>
            <h2 id="dropTitle"></h2>
            <button type="button" class="secondary" id="chooseFiles">Choose files</button>
            <div class="drop-formats" id="dropFormats"></div>
          </div>
          <input id="fileInput" type="file" hidden>
          <div class="file-list" id="fileList" hidden></div>
          <div class="tool-options" id="toolOptions" hidden></div>
          <div class="action-row">
            <button type="button" class="primary" id="runButton" disabled>Convert</button>
            <button type="button" class="secondary" id="cancelButton" hidden>Cancel</button>
            <span class="selection-hint" id="selectionHint"></span>
          </div>
          <div class="status" id="status" role="status" aria-live="polite" hidden></div>
          <div class="progress-card" id="progress" hidden>
            <div class="progress-heading"><span id="progressLabel">Converting…</span></div>
            <div class="progress-track"><div class="progress-bar"></div></div>
          </div>
          <section class="result-card" id="tableResult" hidden aria-labelledby="tableResultTitle">
            <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="tableResultTitle">Table ready</h2><p id="tableMeta"></p></div></div>
            <div class="note" id="tableNotes" hidden></div>
            <div class="result-actions">
              <button type="button" class="primary" id="downloadTable"><svg class="icon"><use href="#i-download"></use></svg>Download Excel</button>
              <button type="button" class="quiet" id="startOverTable">Reset</button>
              <div class="ai-controls"><select id="model" aria-label="Local Ollama model" hidden></select><button type="button" class="secondary" id="aiButton" hidden><svg class="icon"><use href="#i-spark"></use></svg>AI re-read</button><span class="ai-hint" id="aiHint"></span></div>
            </div>
            <div class="table-preview-head"><strong>Editable preview</strong><span>Click to edit · × removes a row</span></div>
            <div class="wrap"><table id="tbl"></table></div>
          </section>
          <section class="result-card" id="fileResult" hidden aria-labelledby="fileResultTitle">
            <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="fileResultTitle">Conversion complete</h2><p id="fileMeta"></p></div></div>
            <div class="note" id="fileNote" hidden></div>
            <img class="preview" id="preview" alt="Converted page preview" hidden>
            <div class="result-actions"><a class="primary" id="downloadFile" download><svg class="icon"><use href="#i-download"></use></svg><span id="downloadLabel">Download file</span></a><button type="button" class="quiet" id="startOverFile">Convert another</button></div>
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
  {id:"from-pdf",label:"From PDF",icon:"file-out",ids:["xlsx","docx","pptx","jpeg","png","tiff","bmp","text","markdown","html","csv","pdfJson"]},
  {id:"create-pdf",label:"To PDF",icon:"file-plus",ids:["wordPdf","excelPdf","imagesPdf","textPdf","markdownPdf","htmlPdf"]},
  {id:"tools",label:"Edit PDF",icon:"sliders",ids:["merge","split","extract","delete","reorder","rotate","compress","watermark","pageNumbers"]},
  {id:"convert",label:"Other formats",icon:"swap",ids:["docxText","docxHtml","xlsxCsv","xlsxJson","csvXlsx","jsonCsv"]},
  {id:"video",label:"Video",icon:"video",ids:["videoConvert","extractAudio","videoCompress","videoGif","videoTrim","videoMute"]},
  {id:"audio",label:"Audio",icon:"music",ids:["audioConvert","audioTrim"]},
  {id:"image",label:"Images",icon:"image",ids:["imageConvert","imageResize","imageCompress","imageStrip","svgPng"]}
];
const VIDEO_TYPES=".mp4,.mov,.mkv,.webm,.avi,.m4v,.mpg,.mpeg,.wmv,.flv,.3gp";
const AUDIO_TYPES=".mp3,.m4a,.wav,.ogg,.opus,.flac,.aac,.wma,.aiff,.amr";
const MAX_UPLOAD=200*1024*1024,MAX_MEDIA=10*1024*1024*1024;
const isMedia=tool=>/^\/api\/(video|audio)-/.test(tool.endpoint||"");
const TOOLS={
  xlsx:{group:"from-pdf",name:"Excel",title:"PDF to Excel",icon:"table",accept:".pdf,.png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff",formats:"PDF, PNG, JPG, WEBP, BMP, TIFF",drop:"Drop PDF or image",description:"Extract tables into editable Excel.",action:"Extract table"},
  docx:{group:"from-pdf",name:"Word",title:"PDF to Word",icon:"word",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Create an editable Word document.",action:"Convert to Word"},
  pptx:{group:"from-pdf",name:"PowerPoint",title:"PDF to PowerPoint",icon:"slides",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"One widescreen slide per page.",action:"Convert to PowerPoint"},
  jpeg:{group:"from-pdf",name:"JPEG",title:"PDF to JPEG",icon:"image",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Render pages as JPG images.",action:"Convert to JPEG",options:"dpi"},
  png:{group:"from-pdf",name:"PNG",title:"PDF to PNG",icon:"png",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Render pages as lossless PNGs.",action:"Convert to PNG",options:"dpi"},
  tiff:{group:"from-pdf",name:"TIFF",title:"PDF to TIFF",icon:"tiff",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Save every page in one multipage TIFF.",action:"Convert to TIFF",options:"dpi"},
  bmp:{group:"from-pdf",name:"BMP",title:"PDF to BMP",icon:"bmp",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Render pages as BMP images.",action:"Convert to BMP",options:"dpi"},
  text:{group:"from-pdf",name:"Text",title:"PDF to Text",icon:"text",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Extract text, with OCR for scans.",action:"Extract text"},
  csv:{group:"from-pdf",name:"CSV",title:"PDF to CSV",icon:"csv",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Export table data as UTF-8 CSV.",action:"Extract CSV"},
  html:{group:"from-pdf",name:"HTML",title:"PDF to HTML",icon:"code",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Create a standalone HTML page.",action:"Convert to HTML"},
  markdown:{group:"from-pdf",name:"Markdown",title:"PDF to Markdown",icon:"markdown",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Export text with page headings.",action:"Convert to Markdown"},
  pdfJson:{group:"from-pdf",name:"JSON",title:"PDF to JSON",icon:"json",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Export page text, dimensions, tables, and metadata.",action:"Convert to JSON"},
  imagesPdf:{group:"create-pdf",name:"Images",title:"Images to PDF",icon:"image",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Drop images",description:"Combine images into one PDF.",action:"Create PDF",multiple:true,minFiles:1},
  wordPdf:{group:"create-pdf",name:"Word",title:"Word to PDF",icon:"word",accept:".docx",formats:"DOCX",drop:"Drop Word document",description:"Convert DOCX files locally.",action:"Convert to PDF"},
  excelPdf:{group:"create-pdf",name:"Excel",title:"Excel to PDF",icon:"table",accept:".xlsx",formats:"XLSX",drop:"Drop Excel workbook",description:"Create printable workbook tables.",action:"Convert to PDF"},
  textPdf:{group:"create-pdf",name:"Text",title:"Text to PDF",icon:"text",accept:".txt,.text",formats:"TXT",drop:"Drop text file",description:"Turn plain text into a clean, printable PDF.",action:"Create PDF"},
  markdownPdf:{group:"create-pdf",name:"Markdown",title:"Markdown to PDF",icon:"markdown",accept:".md,.markdown",formats:"MD, MARKDOWN",drop:"Drop Markdown file",description:"Render headings, lists, tables, and code as PDF.",action:"Create PDF"},
  htmlPdf:{group:"create-pdf",name:"HTML",title:"HTML to PDF",icon:"code",accept:".html,.htm",formats:"HTML, HTM",drop:"Drop HTML file",description:"Render HTML offline; external resources are blocked.",action:"Create PDF"},
  merge:{group:"tools",name:"Merge",title:"Merge PDFs",icon:"merge",accept:".pdf",formats:"PDF",drop:"Drop PDFs",description:"Combine PDFs in your chosen order.",action:"Merge PDFs",multiple:true,minFiles:2},
  split:{group:"tools",name:"Split",title:"Split PDF Pages",icon:"split",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Save each page as a separate PDF in one ZIP.",action:"Split PDF"},
  compress:{group:"tools",name:"Compress",title:"Compress PDF",icon:"compress",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Shrink pictures and remove duplicate data.",action:"Compress PDF",options:"compress"},
  watermark:{group:"tools",name:"Watermark",title:"Watermark PDF",icon:"watermark",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Add a diagonal text watermark to every page.",action:"Add watermark",options:"watermark"},
  pageNumbers:{group:"tools",name:"Page numbers",title:"Add Page Numbers",icon:"numbers",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Place page numbers in the footer of every page.",action:"Add page numbers",options:"pageNumbers"},
  extract:{group:"tools",name:"Extract pages",title:"Extract PDF Pages",icon:"extract",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Keep only the pages you choose.",action:"Extract pages",options:"pages"},
  delete:{group:"tools",name:"Delete pages",title:"Delete PDF Pages",icon:"trash",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Remove selected pages and keep the rest.",action:"Delete pages",options:"pages"},
  reorder:{group:"tools",name:"Reorder",title:"Reorder PDF Pages",icon:"reorder",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Arrange every page in a new order.",action:"Reorder pages",options:"reorder"},
  rotate:{group:"tools",name:"Rotate",title:"Rotate PDF Pages",icon:"rotate",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Turn every page clockwise.",action:"Rotate PDF",options:"rotation"},
  imageConvert:{group:"image",name:"Convert",title:"Convert Image Formats",icon:"swap",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Drop images",description:"Convert one or many images to a new format.",action:"Convert images",multiple:true,minFiles:1,options:"image"},
  docxText:{group:"convert",name:"Word to Text",title:"Word to Text",icon:"text",accept:".docx",formats:"DOCX",drop:"Drop Word document",description:"Export paragraphs and tables as plain text.",action:"Extract text"},
  docxHtml:{group:"convert",name:"Word to HTML",title:"Word to HTML",icon:"code",accept:".docx",formats:"DOCX",drop:"Drop Word document",description:"Export paragraphs and tables as standalone HTML.",action:"Convert to HTML"},
  xlsxCsv:{group:"convert",name:"Excel to CSV",title:"Excel to CSV",icon:"csv",accept:".xlsx",formats:"XLSX",drop:"Drop Excel workbook",description:"Export one worksheet as CSV or all sheets as a ZIP.",action:"Convert to CSV"},
  xlsxJson:{group:"convert",name:"Excel to JSON",title:"Excel to JSON",icon:"json",accept:".xlsx",formats:"XLSX",drop:"Drop Excel workbook",description:"Export every worksheet as structured rows.",action:"Convert to JSON"},
  csvXlsx:{group:"convert",name:"CSV to Excel",title:"CSV to Excel",icon:"table",accept:".csv",formats:"CSV",drop:"Drop CSV file",description:"Create a formatted workbook from CSV rows.",action:"Create Excel"},
  jsonCsv:{group:"convert",name:"JSON to CSV",title:"JSON to CSV",icon:"csv",accept:".json",formats:"JSON",drop:"Drop JSON file",description:"Flatten an array of objects into CSV columns.",action:"Convert to CSV"},
  videoConvert:{group:"video",name:"Convert",title:"Convert Video",icon:"video",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Drop video",description:"Convert to MP4, WebM, MOV or MKV.",action:"Convert video",endpoint:"/api/video-convert",options:"videoFormat"},
  videoCompress:{group:"video",name:"Compress",title:"Compress Video",icon:"compress",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Drop video",description:"Make a smaller MP4.",action:"Compress video",endpoint:"/api/video-compress",options:"compress"},
  videoGif:{group:"video",name:"GIF",title:"Video to GIF",icon:"film",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Drop video",description:"Turn a short clip into an animated GIF.",action:"Make GIF",endpoint:"/api/video-gif",options:"gif"},
  videoTrim:{group:"video",name:"Trim",title:"Trim Video",icon:"split",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Drop video",description:"Keep one part of a video.",action:"Trim video",endpoint:"/api/video-trim",options:"trim"},
  videoMute:{group:"video",name:"Mute",title:"Remove Video Sound",icon:"mute",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Drop video",description:"Remove the sound without re-encoding.",action:"Remove sound",endpoint:"/api/video-mute"},
  audioConvert:{group:"audio",name:"Convert",title:"Convert Audio",icon:"music",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Drop audio",description:"Convert to MP3, M4A, WAV, OGG or FLAC.",action:"Convert audio",endpoint:"/api/audio-convert",options:"audioFormat"},
  extractAudio:{group:"video",name:"To audio",title:"Video to Audio",icon:"music",accept:VIDEO_TYPES,formats:"MP4, MOV, MKV, WEBM, AVI",drop:"Drop video",description:"Save the sound of a video.",action:"Extract audio",endpoint:"/api/audio-convert",options:"audioFormat"},
  audioTrim:{group:"audio",name:"Trim",title:"Trim Audio",icon:"split",accept:AUDIO_TYPES,formats:"MP3, M4A, WAV, OGG, FLAC",drop:"Drop audio",description:"Keep one part of a recording.",action:"Trim audio",endpoint:"/api/audio-trim",options:"trim"},
  imageResize:{group:"image",name:"Resize",title:"Resize Images",icon:"resize",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Drop images",multiple:true,minFiles:1,description:"Shrink pictures to fit a size.",action:"Resize",endpoint:"/api/image-resize",options:"resize"},
  imageCompress:{group:"image",name:"Compress",title:"Compress Images",icon:"compress",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Drop images",multiple:true,minFiles:1,description:"Make picture files smaller.",action:"Compress",endpoint:"/api/image-compress",options:"compress"},
  imageStrip:{group:"image",name:"Remove data",title:"Remove Photo Metadata",icon:"eraser",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.avif,.heic,.heif",formats:"PNG, JPG, WEBP, AVIF, HEIC, TIFF, BMP",drop:"Drop images",multiple:true,minFiles:1,description:"Remove location and camera details.",action:"Remove metadata",endpoint:"/api/image-strip"},
  svgPng:{group:"image",name:"SVG to PNG",title:"SVG to PNG",icon:"png",accept:".svg",formats:"SVG",drop:"Drop SVG",description:"Render an SVG in your browser.",action:"Create PNG",endpoint:"",options:"svg"}
};
const nav=$("#toolNav"),fileInput=$("#fileInput"),dropzone=$("#dropzone"),search=$("#toolSearch");
let currentTool=null,files=[],controller=null,busy=false,outUrl=null,tableSource="table",tableFile=null,operationId=0,groupFilter="all",homeScroll=0;
const icon=name=>`<svg class="icon" aria-hidden="true"><use href="#i-${name}"></use></svg>`;
const formatBytes=bytes=>{if(bytes<1024)return `${bytes} B`;if(bytes<1048576)return `${(bytes/1024).toFixed(1)} KB`;if(bytes<1073741824)return `${(bytes/1048576).toFixed(1)} MB`;return `${(bytes/1073741824).toFixed(2)} GB`};
const stem=name=>name.replace(/\.[^.]+$/,"")||"document";
const badge=name=>`<span class="badge">${icon(name)}</span>`;
const toolTotal=Object.keys(TOOLS).length;

const card=id=>{const tool=TOOLS[id];return `<a class="tool-card" href="#${id}" data-tool="${id}" aria-label="${tool.title}" title="${tool.description}">${badge(tool.icon)}<span>${tool.name}</span></a>`};
nav.innerHTML=GROUPS.map(group=>`<section class="group" data-group="${group.id}" aria-labelledby="group-${group.id}"><header class="group-head">${badge(group.icon)}<h2 id="group-${group.id}">${group.label}</h2></header><div class="tool-grid">${group.ids.map(card).join("")}</div></section>`).join("");
$("#filters").innerHTML=[{id:"all",label:"All"},...GROUPS].map(item=>`<button type="button" class="filter" data-filter="${item.id}" data-group="${item.id}" aria-pressed="${item.id==="all"}"><i aria-hidden="true"></i>${item.label}</button>`).join("");

function filterTools(){
  const words=search.value.trim().toLowerCase().split(/\s+/).filter(Boolean);let visible=0;
  nav.querySelectorAll(".group").forEach(group=>{
    const included=words.length>0||groupFilter==="all"||group.dataset.group===groupFilter;let groupVisible=0;
    group.querySelectorAll("[data-tool]").forEach(link=>{
      const tool=TOOLS[link.dataset.tool],text=`${tool.name} ${tool.title} ${tool.formats}`.toLowerCase(),match=included&&words.every(word=>text.includes(word));
      link.hidden=!match;if(match){groupVisible++}
    });
    group.hidden=groupVisible===0;visible+=groupVisible;
  });
  $("#filters").querySelectorAll("[data-filter]").forEach(button=>button.setAttribute("aria-pressed",String(button.dataset.filter===(words.length?"all":groupFilter))));
  $("#toolCount").textContent=visible===toolTotal?toolTotal:`${visible}/${toolTotal}`;
  $("#noResults").hidden=visible>0;
}

function setStatus(message="",type=""){
  const status=$("#status");status.textContent=message;status.className=`status ${type}`.trim();status.hidden=!message;
  status.setAttribute("role",type==="error"?"alert":"status");
}
function setTool(id){
  if(!TOOLS[id])return;
  operationId++;if(controller)controller.abort();controller=null;busy=false;
  $("#cancelButton").hidden=true;$("#chooseFiles").disabled=false;fileInput.disabled=false;$("#progress").hidden=true;
  currentTool=id;files=[];resetWorkspace();
  const tool=TOOLS[id],group=GROUPS.find(item=>item.id===tool.group);
  $("#toolView").dataset.group=group.id;$("#railTitle").textContent=group.label;
  $("#railList").innerHTML=group.ids.map(other=>`<a class="rail-link" href="#${other}" data-tool="${other}"${other===id?' aria-current="true"':""}>${badge(TOOLS[other].icon)}<span>${TOOLS[other].name}</span></a>`).join("");
  $("#toolTitle").textContent=tool.title;
  $("#headerIcon").innerHTML=icon(tool.icon);$("#dropTitle").textContent=tool.drop||(tool.multiple?"Drop your files here":"Drop your document here");
  $("#dropFormats").innerHTML=tool.formats.split(", ").map(format=>`<span>${format}</span>`).join("");$("#runButton").textContent=tool.action;
  $("#chooseFiles").textContent=tool.multiple?"Choose files":"Choose file";
  fileInput.accept=tool.accept;fileInput.multiple=Boolean(tool.multiple);
  const options=$("#toolOptions");options.hidden=!tool.options;
  if(tool.options==="dpi")options.innerHTML='<div class="field"><label for="dpi">Resolution</label><select id="dpi"><option value="100">100 dpi</option><option value="150" selected>150 dpi</option><option value="200">200 dpi</option><option value="300">300 dpi</option></select></div>';
  else if(tool.options==="pages")options.innerHTML='<div class="field"><label for="pages">Pages</label><input id="pages" inputmode="numeric" placeholder="1-3, 5, 8-10" autocomplete="off"></div><div class="field-help">Use commas and ranges, such as 1-3,5.</div>';
  else if(tool.options==="reorder")options.innerHTML='<div class="field"><label for="pages">New page order</label><input id="pages" inputmode="numeric" placeholder="3, 1, 2" autocomplete="off"></div><div class="field-help">List every page exactly once, separated by commas.</div>';
  else if(tool.options==="videoFormat")options.innerHTML='<div class="field"><label for="outFormat">Output format</label><select id="outFormat"><option value="mp4">MP4</option><option value="webm">WebM</option><option value="mov">MOV</option><option value="mkv">MKV</option></select></div>';
  else if(tool.options==="audioFormat")options.innerHTML='<div class="field"><label for="outFormat">Output format</label><select id="outFormat"><option value="mp3">MP3</option><option value="m4a">M4A</option><option value="wav">WAV</option><option value="ogg">OGG</option><option value="flac">FLAC</option></select></div><div class="field"><label for="bitrate">Bitrate</label><select id="bitrate"><option value="128">128 kbps</option><option value="192" selected>192 kbps</option><option value="320">320 kbps</option></select></div>';
  else if(tool.options==="trim")options.innerHTML='<div class="field"><label for="clipStart">Start</label><input id="clipStart" placeholder="0:00" value="" autocomplete="off"></div><div class="field"><label for="clipEnd">End</label><input id="clipEnd" placeholder="end of file" value="" autocomplete="off"></div>';
  else if(tool.options==="gif")options.innerHTML='<div class="field"><label for="clipStart">Start</label><input id="clipStart" placeholder="0:00" value="" autocomplete="off"></div><div class="field"><label for="clipLength">Seconds (max 60)</label><input id="clipLength" placeholder="5" value="5" autocomplete="off"></div><div class="field"><label for="gifWidth">Width</label><select id="gifWidth"><option value="320">320 px</option><option value="480" selected>480 px</option><option value="720">720 px</option></select></div><div class="field"><label for="gifFps">Frames per second</label><select id="gifFps"><option value="8">8</option><option value="10" selected>10</option><option value="15">15</option></select></div>';
  else if(tool.options==="resize")options.innerHTML='<div class="field"><label for="maxWidth">Max width (px)</label><input id="maxWidth" placeholder="1920" value="1920" autocomplete="off"></div><div class="field"><label for="maxHeight">Max height (px)</label><input id="maxHeight" placeholder="any" value="" autocomplete="off"></div>';
  else if(tool.options==="svg")options.innerHTML='<div class="field"><label for="svgWidth">Width (px)</label><input id="svgWidth" placeholder="1024" value="1024" autocomplete="off"></div>';
  else if(tool.options==="compress")options.innerHTML='<div class="field"><label for="level">Compression</label><select id="level"><option value="light">Light · best quality</option><option value="recommended" selected>Recommended</option><option value="strong">Strong · smallest file</option></select></div>';
  else if(tool.options==="rotation")options.innerHTML='<div class="field"><label for="rotation">Rotation</label><select id="rotation"><option value="90">90°</option><option value="180">180°</option><option value="270">270°</option></select></div>';
  else if(tool.options==="watermark")options.innerHTML='<div class="field"><label for="watermark">Watermark text</label><input id="watermark" maxlength="80" value="CONFIDENTIAL" autocomplete="off"></div><div class="field"><label for="opacity">Opacity</label><select id="opacity"><option value="0.05">5%</option><option value="0.10">10%</option><option value="0.15" selected>15%</option><option value="0.25">25%</option><option value="0.40">40%</option></select></div><div class="field"><label for="watermarkSize">Size</label><select id="watermarkSize"><option value="small">Small</option><option value="medium" selected>Medium</option><option value="large">Large</option></select></div>';
  else if(tool.options==="pageNumbers")options.innerHTML='<div class="field"><label for="position">Position</label><select id="position"><option value="left">Bottom left</option><option value="center" selected>Bottom center</option><option value="right">Bottom right</option></select></div><div class="field"><label for="startNumber">Start at</label><input id="startNumber" type="number" min="1" step="1" value="1"></div>';
  else if(tool.options==="image")options.innerHTML='<div class="field"><label for="imageFormat">Output format</label><select id="imageFormat"><option value="png">PNG</option><option value="jpeg">JPEG</option><option value="webp">WebP</option><option value="avif">AVIF</option><option value="bmp">BMP</option><option value="tiff">TIFF</option></select></div><div class="field"><label for="imageQuality">Quality</label><select id="imageQuality"><option value="95">High · 95</option><option value="85" selected>Balanced · 85</option><option value="70">Smaller · 70</option></select></div><div class="field-help">Quality applies to JPEG, WebP and AVIF. Multiple files download as a ZIP.</div>';
  renderFiles();
}
// The URL hash picks the view: "#merge" opens a tool, anything else shows the grouped home screen.
// Going home keeps the open tool's files and result; opening another tool resets them.
function route(){
  const id=location.hash.slice(1),open=Object.hasOwn(TOOLS,id),wasHome=!$("#home").hidden;
  if(open&&wasHome)homeScroll=scrollY;
  if(open&&id!==currentTool)setTool(id);
  $("#home").hidden=open;$("#toolView").hidden=!open;
  document.title=open?`${TOOLS[id].title} — Qilvestoir`:"Qilvestoir — Same words. New clothes.";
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
    try{response=await fetch(`/api/jobs/${job}`,{cache:"no-store"});status=await response.json()}catch(e){continue}
    if(response.status===404||status.state==="error"){forgetResult(job);continue}
    if(!response.ok||status.state!=="done")continue;
    const row=document.createElement("div");row.className="file-row result-row";
    const copy=document.createElement("div"),name=document.createElement("div"),meta=document.createElement("div");
    name.className="file-name";name.textContent=status.filename;meta.className="file-meta";
    meta.textContent=`${formatBytes(status.size)} · deleted in ${timeLeft(status.expires_in)}`;copy.append(name,meta);
    const actions=document.createElement("div");actions.className="file-actions";
    const link=document.createElement("a");link.className="secondary";link.href=`/api/jobs/${job}/result`;link.download=status.filename;link.textContent="Download";
    const remove=document.createElement("button");remove.type="button";remove.className="icon-button danger";remove.innerHTML=icon("x");remove.title="Delete now";remove.setAttribute("aria-label",`Delete ${status.filename} now`);
    remove.onclick=async()=>{if(!confirm(`Delete ${status.filename} for good?`))return;try{await fetch(`/api/jobs/${job}/cancel`,{method:"POST"})}catch(e){return}forgetResult(job);renderResults()};
    actions.append(link,remove);row.append(copy,actions);rows.push(row);
  }
  if(turn!==resultsRender)return;
  $("#resultList").replaceChildren(...rows);$("#results").hidden=rows.length===0;
}
function resetWorkspace(){
  files=[];if(outUrl){URL.revokeObjectURL(outUrl);outUrl=null}
  $("#tableResult").hidden=true;$("#fileResult").hidden=true;$("#progress").hidden=true;$("#preview").hidden=true;
  setStatus();renderFiles();
}
function validFile(file){
  const tool=TOOLS[currentTool],extensions=tool.accept.split(",");
  return extensions.some(extension=>file.name.toLowerCase().endsWith(extension));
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
  if(total>(isMedia(tool)?MAX_MEDIA:MAX_UPLOAD)){files=[];setStatus(`Uploads are limited to ${isMedia(tool)?"10 GB":"200 MB"}.`,"error")}
  else if(rejected.length)setStatus(`Can't use ${rejected.join(", ")}.`,"error");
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
    if(currentTool==="merge"&&index>0){const up=document.createElement("button");up.type="button";up.className="icon-button";up.innerHTML=icon("up");up.setAttribute("aria-label",`Move ${file.name} up`);up.disabled=busy;up.onclick=()=>{if(busy)return;const item=files.splice(index,1)[0];files.splice(index-1,0,item);renderFiles()};actions.append(up)}
    if(currentTool==="merge"&&index<files.length-1){const down=document.createElement("button");down.type="button";down.className="icon-button";down.innerHTML=icon("down");down.setAttribute("aria-label",`Move ${file.name} down`);down.disabled=busy;down.onclick=()=>{if(busy)return;const item=files.splice(index,1)[0];files.splice(index+1,0,item);renderFiles()};actions.append(down)}
    const remove=document.createElement("button");remove.type="button";remove.className="icon-button danger";remove.innerHTML=icon("x");remove.setAttribute("aria-label",`Remove ${file.name}`);remove.disabled=busy;remove.onclick=()=>{if(busy)return;files.splice(index,1);renderFiles()};actions.append(remove);
    row.append(badge,copy,actions);list.append(row);
  });
  const enough=files.length>=(tool.minFiles||1);$("#runButton").disabled=!enough||busy;
  $("#selectionHint").textContent=!files.length?"":!enough?`Add ${(tool.minFiles||1)-files.length} more`:`${files.length} ${files.length===1?"file":"files"} ready`;
}
function beginBusy(label,keepResults=false){
  const operation=++operationId;if(controller)controller.abort();controller=new AbortController();busy=true;
  $("#runButton").disabled=true;$("#cancelButton").hidden=false;$("#chooseFiles").disabled=true;fileInput.disabled=true;
  setProgress(label,null);$("#progress").hidden=false;if(!keepResults){$("#tableResult").hidden=true;$("#fileResult").hidden=true}setStatus();renderFiles();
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
  const cancel=()=>fetch(`/api/jobs/${job}/cancel`,{method:"POST"}).catch(()=>{});
  if(signal.aborted){cancel();throw new DOMException("Cancelled","AbortError")}
  signal.addEventListener("abort",cancel);
  saveResults([job,...savedResults().filter(id=>id!==job)]);  // remembered from the start, in case of a reload
  try{
    let failures=0;
    for(;;){
      let status;
      try{
        const response=await fetch(`/api/jobs/${job}`,{signal,cache:"no-store"});status=await response.json();
        if(!response.ok)throw Object.assign(new Error(status.error||"The conversion failed."),{final:true});
        failures=0;
      }catch(error){
        if(error.final||error.name==="AbortError"||++failures>10)throw error;  // ride out short network drops
        await new Promise(done=>setTimeout(done,2000));continue;
      }
      if(status.state==="error")throw new Error(status.error);
      if(status.state==="done")return {...status,job};
      setProgress(status.state==="queued"?"Waiting for another conversion…":"Converting…",status.state==="running"?status.progress:null);
      await new Promise(done=>setTimeout(done,1000));
    }
  }finally{signal.removeEventListener("abort",cancel)}
}
// The result is downloaded straight from the server, so a large file never has to fit in the page.
function showJobResult(status){
  if(outUrl){URL.revokeObjectURL(outUrl);outUrl=null}
  const url=`/api/jobs/${status.job}/result`;
  $("#downloadFile").href=url;$("#downloadFile").download=status.filename;$("#downloadLabel").textContent=`Download ${status.filename}`;
  $("#fileMeta").textContent=`${formatBytes(status.size)} · kept for 2 days`;
  const note=$("#fileNote");note.textContent=status.method||"";note.hidden=!status.method;
  const preview=$("#preview"),show=status.mime==="image/gif"&&status.size<30*1048576;preview.hidden=!show;if(show)preview.src=url;
  $("#fileResult").hidden=false;animateResult($("#fileResult"));
}
async function request(url,options){
  const response=await fetch(url,{...options,signal:controller?.signal});
  const type=response.headers.get("content-type")||"";
  if(type.includes("json")){const payload=await response.json();if(!response.ok||payload.error)throw new Error(payload.error||"The conversion failed.");return payload}
  if(!response.ok)throw new Error("The conversion failed. Please try again.");return response;
}
function animateResult(card){
  if(document.body.dataset.input==="keyboard"||matchMedia("(prefers-reduced-motion: reduce)").matches)return;
  card.animate([{opacity:0,transform:"translateY(8px) scale(.985)"},{opacity:1,transform:"translateY(0) scale(1)"}],{duration:240,easing:"cubic-bezier(.23,1,.32,1)"});
}
function fallbackName(tool,blobType,sourceName="document"){
  const base=stem(sourceName);
  if(currentTool==="merge")return "merged.pdf";if(currentTool==="imagesPdf")return "images.pdf";
  const extensions={docx:"docx",pptx:"pptx",jpeg:blobType==="application/zip"?"jpeg.zip":"jpg",png:blobType==="application/zip"?"png.zip":"png",tiff:"tiff",bmp:blobType==="application/zip"?"bmp.zip":"bmp",text:"txt",csv:"csv",html:"html",markdown:"md",pdfJson:"json",wordPdf:"pdf",excelPdf:"pdf",textPdf:"pdf",markdownPdf:"pdf",htmlPdf:"pdf",split:"split.zip",compress:"compressed.pdf",watermark:"watermarked.pdf",pageNumbers:"numbered.pdf",extract:"pages.pdf",delete:"pages-removed.pdf",reorder:"reordered.pdf",rotate:"rotated.pdf",docxText:"txt",docxHtml:"html",xlsxCsv:blobType==="application/zip"?"csv.zip":"csv",xlsxJson:"json",csvXlsx:"xlsx",jsonCsv:"csv"};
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
async function runTool(){
  if(busy)return;const tool=TOOLS[currentTool];
  if(files.length<(tool.minFiles||1)){setStatus(`Choose at least ${tool.minFiles||1} ${tool.minFiles===2?"PDF files":"file"} first.`,"error");return}
  if((tool.options==="pages"||tool.options==="reorder")&&!$("#pages").value.trim()){setStatus(tool.options==="reorder"?"Enter every page in the new order, such as 3,1,2.":"Enter the pages you want to use, such as 1-3,5.","error");$("#pages").focus();return}
  if(tool.options==="watermark"&&!$("#watermark").value.trim()){setStatus("Enter watermark text.","error");$("#watermark").focus();return}
  const sourceFiles=[...files],sourceName=sourceFiles[0]?.name||"document";
  const operation=beginBusy("Converting…");
  try{
    if(currentTool==="svgPng"){
      const png=await svgToPng(sourceFiles[0],Number($("#svgWidth").value));if(operation!==operationId)return;
      showFileResult(png,`${stem(sourceName)}.png`,"Rendered by your browser; the file was not uploaded",null,sourceName);
    }else if(currentTool==="xlsx"){
      const payload=await request("/api/convert",{method:"POST",headers:{"X-Filename":encodeURIComponent(sourceName)},body:sourceFiles[0]});
      if(operation!==operationId)return;tableFile=sourceFiles[0];renderTable(payload,sourceName);
    }else{
      let body,headers={};
      if(tool.multiple){const form=new FormData();sourceFiles.forEach(file=>form.append("files",file,file.name));body=form}
      else{body=sourceFiles[0];headers["X-Filename"]=encodeURIComponent(sourceName)}
      if(tool.options==="dpi")headers["X-Dpi"]=$("#dpi").value;
      if(tool.options==="pages"||tool.options==="reorder")headers["X-Pages"]=encodeURIComponent($("#pages").value.trim());
      if(tool.options==="compress")headers["X-Level"]=$("#level").value;
      if(tool.options==="rotation")headers["X-Rotation"]=$("#rotation").value;
      if(tool.options==="watermark"){headers["X-Watermark"]=encodeURIComponent($("#watermark").value.trim());headers["X-Opacity"]=$("#opacity").value;headers["X-Watermark-Size"]=$("#watermarkSize").value}
      if(tool.options==="pageNumbers"){headers["X-Position"]=$("#position").value;headers["X-Start"]=$("#startNumber").value}
      if(tool.options==="image"){headers["X-Image-Format"]=$("#imageFormat").value;headers["X-Quality"]=$("#imageQuality").value}
      const endpoints={docx:"/api/docx",pptx:"/api/pptx",jpeg:"/api/jpeg",png:"/api/png",tiff:"/api/tiff",bmp:"/api/bmp",text:"/api/text",csv:"/api/csv",html:"/api/html",markdown:"/api/markdown",pdfJson:"/api/pdf-to-json",imagesPdf:"/api/images-to-pdf",wordPdf:"/api/docx-to-pdf",excelPdf:"/api/xlsx-to-pdf",textPdf:"/api/text-to-pdf",markdownPdf:"/api/markdown-to-pdf",htmlPdf:"/api/html-to-pdf",merge:"/api/merge-pdf",split:"/api/split-pdf",compress:"/api/compress-pdf",watermark:"/api/watermark-pdf",pageNumbers:"/api/page-numbers-pdf",extract:"/api/extract-pdf",delete:"/api/delete-pdf-pages",reorder:"/api/reorder-pdf",rotate:"/api/rotate-pdf",imageConvert:"/api/image-convert",docxText:"/api/docx-to-text",docxHtml:"/api/docx-to-html",xlsxCsv:"/api/xlsx-to-csv",xlsxJson:"/api/xlsx-to-json",csvXlsx:"/api/csv-to-xlsx",jsonCsv:"/api/json-to-csv"};
      const header=(name,id)=>{headers[name]=encodeURIComponent($(id).value.trim())};
      if(tool.options==="videoFormat"||tool.options==="audioFormat")header("X-Format","#outFormat");
      if(tool.options==="audioFormat")header("X-Bitrate","#bitrate");
      if(tool.options==="trim"){header("X-Start","#clipStart");header("X-End","#clipEnd")}
      if(tool.options==="gif"){header("X-Start","#clipStart");header("X-Length","#clipLength");header("X-Width","#gifWidth");header("X-Fps","#gifFps")}
      if(tool.options==="resize"){header("X-Width","#maxWidth");header("X-Height","#maxHeight")}
      if(isMedia(tool)){const status=await runMediaJob(tool.endpoint,headers,sourceFiles[0]);if(operation===operationId)showJobResult(status);return}
      const response=await request(tool.endpoint||endpoints[currentTool],{method:"POST",headers,body});
      if(operation!==operationId)return;const blob=await response.blob();
      if(operation!==operationId)return;
      let filename=response.headers.get("X-Filename");if(filename)filename=decodeURIComponent(filename);
      showFileResult(blob,filename,response.headers.get("X-Method"),response.headers.get("X-Pages"),sourceName,response.headers.get("X-Rows"));
    }
  }catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message||"The conversion failed.","error")}
  finally{endBusy(operation)}
}
async function downloadTable(){
  if(busy)return;const operation=beginBusy("Preparing output…",true);
  try{const response=await request("/api/xlsx",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(collect())});if(operation!==operationId)return;const blob=await response.blob();if(operation!==operationId)return;const url=URL.createObjectURL(blob),link=document.createElement("a");link.href=url;link.download=`${tableSource}.xlsx`;link.click();setTimeout(()=>URL.revokeObjectURL(url),1000)}
  catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message,"error")}finally{endBusy(operation)}
}
async function rereadWithAi(){
  if(busy||!tableFile)return;const operation=beginBusy("Re-reading with local AI…");
  try{const payload=await request("/api/ai",{method:"POST",headers:{"X-Model":encodeURIComponent($("#model").value),"X-Filename":encodeURIComponent(tableFile.name)},body:tableFile});if(operation!==operationId)return;renderTable(payload,tableFile.name)}
  catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message,"error")}finally{endBusy(operation)}
}
$("#filters").addEventListener("click",event=>{const button=event.target.closest("[data-filter]");if(!button)return;groupFilter=button.dataset.filter;search.value="";filterTools()});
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
const appEvents=new EventSource("/api/events");
async function quitApp(){
  if(busy){setStatus("Finish or cancel the current conversion before quitting.","error");return}
  if(!confirm("Quit Qilvestoir?"))return;
  $("#quitButton").disabled=true;
  try{await fetch("/api/quit",{method:"POST",headers:{"X-Qilvestoir-Quit":"1"}})}catch(e){}
  appEvents.close();
  document.body.innerHTML='<main class="closed-card"><h1>Lamp out.</h1><p>Qilvestoir has stopped. You can close this tab.</p></main>';
}
$("#runButton").onclick=runTool;$("#cancelButton").onclick=()=>controller?.abort();$("#startOverTable").onclick=resetWorkspace;$("#startOverFile").onclick=resetWorkspace;$("#downloadTable").onclick=downloadTable;$("#aiButton").onclick=rereadWithAi;$("#quitButton").onclick=quitApp;
window.addEventListener("hashchange",route);window.addEventListener("popstate",route);
fetch("/api/status").then(response=>response.json()).then(status=>{const models=status.ollama||[];if(models.length){const select=$("#model");select.innerHTML="";models.forEach(name=>select.append(new Option(name,name)));select.hidden=false;$("#aiButton").hidden=false}else $("#aiHint").textContent="Ollama not running";}).catch(()=>{});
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
            raise RequestError("Uploads are limited to 200 MB.", 413)
        body = self.rfile.read(length)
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
            page = PAGE.replace('id="quitButton"', 'id="quitButton" hidden') if KEEP_ALIVE else PAGE
            self._send(200, page.encode(), "text/html; charset=utf-8", {"Cache-Control": "no-store"})
        elif self.path.startswith("/api/jobs/"):
            self._job_get(self.path[len("/api/jobs/"):])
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
                out, pages = compress_pdf(source, self.headers.get("X-Level", "recommended"))
                self._send(200, out, PDF_MIME, result_headers(
                    f"{output_stem(name)}_compressed.pdf", size_change(len(source), len(out)), pages))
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
        if os.environ.get("QILVESTOIR_NO_BROWSER") != "1":
            webbrowser.open(url)
        return
    load_jobs()  # only after the port is ours, so a second launch cannot delete a live one's files
    start_job_cleaner()
    print(f"Qilvestoir is running at {url}  (Ctrl+C to stop)")
    if os.environ.get("QILVESTOIR_NO_BROWSER") != "1":
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        cancel_active_jobs()
        srv.stop()
        srv.server_close()
    print("Qilvestoir stopped. Video and audio results are kept for two days.")


if __name__ == "__main__":
    main()
