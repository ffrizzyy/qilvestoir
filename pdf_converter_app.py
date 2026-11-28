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
    Convert PDF to Excel, Word, PowerPoint, JPEG, PNG, Text, CSV, HTML, or Markdown.
    Create PDFs from images, Word, or Excel. Merge, extract, and rotate PDF pages.

HOW PDF -> EXCEL WORKS (tries in this order)
    1. PDF has ruled tables      -> read them directly (fast, most accurate)
    2. PDF has text but no lines -> rebuild columns from word positions
    3. Scan / photo              -> OCR (rapidocr), then rebuild columns from positions
    + Dates are detected and turned into real Excel dates.
    + Optional button: re-read with a local AI model (Ollama) for hard cases.
    + You can edit every cell in the preview before downloading.
"""
import csv, html, io, json, os, re, shutil, sys, tempfile, threading, time, urllib.request, webbrowser, zipfile
from collections import Counter
from datetime import datetime
from email.parser import BytesParser
from email.policy import default as email_policy
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from statistics import median
from urllib.parse import quote, unquote

PORT = int(os.environ.get("PORT", 8765))
OLLAMA = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434")
TAB_CLOSE_GRACE_SECONDS = 2
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff")
PDF_MIME = "application/pdf"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_UPLOAD_BYTES = 200 * 1024 * 1024
STATE = {}  # last upload (single local user)


class RequestError(RuntimeError):
    def __init__(self, message, status=400):
        super().__init__(message)
        self.status = status


def safe_filename(filename):
    name = re.split(r"[/\\]", unquote(filename or "document"))[-1]
    name = re.sub(r'[\x00-\x1f<>:"/\\|?*]', "_", name).strip(" .")
    return name or "document"


def output_stem(filename):
    return re.sub(r"\.[^.]+$", "", safe_filename(filename)) or "document"


def result_headers(filename, method=None, pages=None):
    headers = {"X-Filename": quote(safe_filename(filename))}
    if method:
        headers["X-Method"] = method
    if pages is not None:
        headers["X-Pages"] = pages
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


def convert(data, filename):
    import pdfplumber
    from PIL import Image
    notes = []
    name = filename.lower()
    STATE.clear()
    STATE.update(name=filename, data=data)
    if name.endswith(IMG_EXT):
        boxes = ocr_boxes(Image.open(io.BytesIO(data)))
        STATE["ocr_lines"] = boxes
        g = grid_from_boxes(boxes)
        if not g:
            raise RuntimeError("No text found in the image.")
        notes.append("Read with OCR: please double-check numbers and spelling.")
        return finalize(g[0], g[1], "OCR (image)", notes)
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        text_chars = sum(len(p.chars) for p in pdf.pages)
        STATE["pages_text"] = [p.extract_text() or "" for p in pdf.pages]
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
        STATE["ocr_lines"] = boxes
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


def ai_reread(model):
    if "pages_text" not in STATE and "ocr_lines" not in STATE:
        raise RuntimeError("Upload a file first.")
    if STATE.get("pages_text") and any(STATE["pages_text"]):
        text = "\n".join(STATE["pages_text"])
    else:
        g = grid_from_boxes(STATE["ocr_lines"])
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


def pdf_font_faces():
    global _PDF_FONT_CACHE
    if _PDF_FONT_CACHE is not None:
        return _PDF_FONT_CACHE
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    windows_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    candidates = [
        ("Sans", os.path.join(windows_fonts, "segoeui.ttf"), os.path.join(windows_fonts, "segoeuib.ttf")),
        ("CJK", os.path.join(windows_fonts, "msyh.ttc"), os.path.join(windows_fonts, "msyhbd.ttc")),
        ("Sans", "/System/Library/Fonts/Supplemental/Arial Unicode.ttf", None),
        ("CJK", "/System/Library/Fonts/Supplemental/Songti.ttc", None),
        ("Sans", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("Sans", "/Library/Fonts/Arial Unicode.ttf", None),
    ]
    faces = {}
    normal_name, bold_name = "Helvetica", "Helvetica-Bold"
    for key, normal_path, bold_path in candidates:
        if not os.path.isfile(normal_path):
            continue
        name = f"Qilvestoir{key}"
        bold = f"Qilvestoir{key}Bold"
        try:
            pdfmetrics.registerFont(TTFont(name, normal_path, subfontIndex=0))
            if bold_path and os.path.isfile(bold_path):
                pdfmetrics.registerFont(TTFont(bold, bold_path, subfontIndex=0))
            else:
                bold = name
            pdfmetrics.registerFontFamily(name, normal=name, bold=bold, italic=name, boldItalic=bold)
        except Exception:
            continue
        faces[name] = pdfmetrics.getFont(name).face.charToGlyph
        if bold != name:
            faces[bold] = pdfmetrics.getFont(bold).face.charToGlyph
        if normal_name == "Helvetica":
            normal_name, bold_name = name, bold
    _PDF_FONT_CACHE = normal_name, bold_name, faces
    return _PDF_FONT_CACHE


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
def build_xlsx(columns, rows, date_cols):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ncol = len(columns)
    int_cols = {c for c in range(ncol) if c not in date_cols
                and all((not r[c]) or (r[c].isdigit() and str(int(r[c])) == r[c]) for r in rows)
                and any(r[c] for r in rows)}
    ws.append(columns)
    for r in rows:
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
            elif c in int_cols:
                out.append(int(v))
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
        longest = max((len(str(ws.cell(r, c + 1).value or "")) for r in range(1, ws.max_row + 1)), default=8)
        ws.column_dimensions[L].width = min(max(longest + 2, 10), 50)
        if c in date_cols:
            for row in ws.iter_rows(min_row=2, min_col=c + 1, max_col=c + 1):
                row[0].number_format = "d mmm yyyy"
                row[0].alignment = Alignment(horizontal="center", vertical="top")
        if c in int_cols:
            for row in ws.iter_rows(min_row=2, min_col=c + 1, max_col=c + 1):
                row[0].alignment = Alignment(horizontal="center", vertical="top")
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
        used_ocr = False
        if texts and not any(text.strip() for text in texts):
            for index, page in enumerate(pdf.pages):
                image = page.to_image(resolution=200).original
                boxes = ocr_boxes(image)
                texts[index] = "\n".join(line[4] for line in lines_from_boxes(boxes)).strip()
                used_ocr = used_ocr or bool(texts[index])
    if not any(text.strip() for text in texts):
        raise RuntimeError("No text found. For scans, install rapidocr-onnxruntime and try again.")
    method = "OCR text extraction" if used_ocr else "PDF text extraction"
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


def table_to_csv(table):
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    writer.writerow([spreadsheet_text(value) for value in table["columns"]])
    writer.writerows([[spreadsheet_text(value) for value in row] for row in table["rows"]])
    return output.getvalue().encode("utf-8-sig")


def pdf_to_csv(data, filename):
    table = convert(data, filename)
    return table_to_csv(table), table["method"], len(table["rows"])


def images_to_pdf(files):
    import img2pdf
    from PIL import Image, ImageOps

    pages = []
    for filename, data in files:
        try:
            with Image.open(io.BytesIO(data)) as source:
                image = ImageOps.exif_transpose(source).convert("RGBA")
                background = Image.new("RGB", image.size, "white")
                background.paste(image, mask=image.getchannel("A"))
                dpi = source.info.get("dpi", (150, 150))
                if not isinstance(dpi, tuple) or len(dpi) != 2:
                    dpi = (150, 150)
                dpi = tuple(min(300, max(50, float(value))) for value in dpi)
                output = io.BytesIO()
                background.save(output, "JPEG", quality=95, dpi=dpi)
                pages.append(output.getvalue())
        except Exception as error:
            raise RuntimeError(f"Could not read '{safe_filename(filename)}' as an image.") from error
    return img2pdf.convert(*pages), len(pages)


def docx_to_pdf(data):
    from docx import Document
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    document = Document(io.BytesIO(data))
    normal_font, bold_font, _ = pdf_font_faces()
    styles = getSampleStyleSheet()
    body = ParagraphStyle("BodyClean", parent=styles["BodyText"], fontName=normal_font, fontSize=10,
                          leading=14, spaceAfter=7, alignment=TA_LEFT)
    heading = ParagraphStyle("HeadingClean", parent=styles["Heading2"], fontName=bold_font,
                             fontSize=15, leading=19, spaceBefore=10, spaceAfter=7, textColor=colors.HexColor("#1d1d1f"))
    title = ParagraphStyle("TitleClean", parent=styles["Title"], fontName=bold_font,
                           fontSize=24, leading=28, spaceAfter=14, textColor=colors.HexColor("#1d1d1f"))
    cell = ParagraphStyle("CellClean", parent=body, fontSize=8.5, leading=11, spaceAfter=0)
    story = []
    for block in document.element.body.iterchildren():
        if block.tag.endswith("}p"):
            paragraph = DocxParagraph(block, document)
            if not paragraph.text.strip():
                continue
            style = title if paragraph.style.name == "Title" else heading if paragraph.style.name.startswith("Heading") else body
            story.append(Paragraph(reportlab_text(paragraph.text, style.fontName), style))
        elif block.tag.endswith("}tbl"):
            table = DocxTable(block, document)
            if not table.rows:
                continue
            rows = [[Paragraph(reportlab_text(value.text, cell.fontName), cell) for value in row.cells] for row in table.rows]
            column_count = max(len(row) for row in rows)
            widths = [(A4[0] - 36 * mm) / column_count] * column_count
            rendered = Table(rows, colWidths=widths, repeatRows=1, hAlign="LEFT")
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


def xlsx_to_pdf(data):
    from openpyxl import load_workbook
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import LongTable, PageBreak, Paragraph, SimpleDocTemplate, TableStyle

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
        rendered_rows = []
        for row in rows:
            values = row + [None] * (column_count - len(row))
            rendered_rows.append([Paragraph(reportlab_text("" if value is None else value, cell_style.fontName), cell_style) for value in values])
        widths = []
        for column in range(column_count):
            longest = max((len(str(row[column] or "")) if column < len(row) else 0) for row in rows)
            widths.append(min(max(longest + 2, 8), 32))
        scale = available_width / sum(widths)
        table = LongTable(rendered_rows, colWidths=[width * scale for width in widths], repeatRows=1, hAlign="LEFT")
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


def merge_pdfs(files):
    from pypdf import PdfReader, PdfWriter

    if len(files) < 2:
        raise RuntimeError("Choose at least two PDF files to merge.")
    writer = PdfWriter()
    for filename, data in files:
        need_pdf(filename)
        reader = PdfReader(io.BytesIO(data))
        for page in reader.pages:
            writer.add_page(page)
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
    writer = PdfWriter()
    for page in reader.pages:
        page.rotate(degrees)
        writer.add_page(page)
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue(), len(reader.pages)


def need_pdf(name):
    if not name.lower().endswith(".pdf"):
        raise RuntimeError("Please choose a PDF file for this conversion.")


def need_docx(name):
    if not name.lower().endswith(".docx"):
        raise RuntimeError("Please choose a Word .docx file.")


def need_xlsx(name):
    if not name.lower().endswith(".xlsx"):
        raise RuntimeError("Please choose an Excel .xlsx file.")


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
  --bg:#f4ede0;--surface:rgba(255,252,245,.78);--surface-solid:#fffcf5;--text:#1b2540;--muted:#716b61;
  --line:rgba(27,37,64,.12);--line-strong:rgba(27,37,64,.22);--accent:#b08d57;--accent-hover:#987643;
  --accent-soft:#f1e7d5;--primary:#8c2f39;--primary-hover:#76242d;--focus:#8c2f39;--danger:#8c2f39;--danger-soft:#f8e7e7;
  --success:#3f6b4f;--success-soft:#e9f1ea;
  --shadow:0 24px 70px rgba(27,37,64,.10),0 2px 10px rgba(27,37,64,.04);
  --ease-out:cubic-bezier(.23,1,.32,1);--ease-in-out:cubic-bezier(.77,0,.175,1);--theme-duration:180ms
}
html[data-theme="dark"]{
  --bg:#1b2540;--surface:rgba(244,237,224,.06);--surface-solid:#222f4d;--text:#f4ede0;--muted:#b8b0a2;
  --line:rgba(244,237,224,.12);--line-strong:rgba(244,237,224,.22);--accent:#c9a15f;--accent-hover:#dfb878;
  --accent-soft:rgba(201,161,95,.13);--primary:#8c2f39;--primary-hover:#a23a46;--focus:#c9a15f;--danger:#e38b93;--danger-soft:rgba(140,47,57,.20);
  --success:#9fc4a9;--success-soft:rgba(63,107,79,.25);
  --shadow:0 24px 70px rgba(0,0,0,.24),0 2px 10px rgba(0,0,0,.14)
}
*{box-sizing:border-box}
[hidden]{display:none!important}
html{min-width:320px;background:var(--bg)}
body{margin:0;min-height:100vh;color:var(--text);font:15px/1.5 Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",system-ui,sans-serif;
  background:radial-gradient(circle at 8% 0%,rgba(176,141,87,.10),transparent 34rem),radial-gradient(circle at 94% 100%,rgba(140,47,57,.06),transparent 32rem),var(--bg)}
button,input,select{font:inherit;color:inherit}
button,a{-webkit-tap-highlight-color:transparent;touch-action:manipulation}
button{cursor:pointer}
button:disabled{cursor:default;opacity:.45}
button:not(:disabled),a{transition:transform 160ms var(--ease-out),background-color 160ms ease,border-color 160ms ease,box-shadow 160ms ease,color 160ms ease}
button:not(:disabled):active,a:active{transform:scale(.97)}
:focus-visible{outline:3px solid var(--focus);outline-offset:3px}
.svg-sprite{position:absolute;width:0;height:0;overflow:hidden}
.icon{width:20px;height:20px;display:block;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;flex:none}
.app-shell{max-width:1440px;margin:0 auto;padding:22px clamp(14px,2.5vw,34px) 40px}
.topbar{display:flex;align-items:center;justify-content:space-between;gap:20px;margin-bottom:22px;padding:0 4px}
.brand{display:flex;align-items:center;gap:12px;min-width:0}
.brand-mark{position:relative;display:grid;place-items:center;width:48px;height:48px;flex:none}
.brand-svg{display:block;grid-area:1/1;width:48px;height:48px;transition:opacity var(--theme-duration) var(--ease-out),transform var(--theme-duration) var(--ease-out)}
.brand-svg-dark{opacity:0;transform:scale(.96)}
html[data-theme="dark"] .brand-svg-light{opacity:0;transform:scale(.96)}
html[data-theme="dark"] .brand-svg-dark{opacity:1;transform:scale(1)}
.brand-name{display:block;font:600 21px/1.15 Georgia,"Times New Roman",serif;letter-spacing:.025em}
.brand-tagline{display:block;margin-top:3px;color:var(--muted);font:italic 11.5px/1.3 Georgia,"Times New Roman",serif}
.privacy-pill{display:flex;align-items:center;gap:8px;padding:9px 13px;border:1px solid var(--line);border-radius:999px;
  background:var(--surface);backdrop-filter:blur(18px) saturate(150%);color:var(--text);font-size:12px;white-space:nowrap}
.privacy-pill .icon{width:15px;height:15px;color:var(--success)}
.privacy-pill strong{font-weight:600}
.topbar-actions{display:flex;align-items:center;gap:8px}
.closed-card{min-height:100vh;display:grid;place-content:center;justify-items:center;padding:24px;text-align:center}
.closed-card h1{margin:0;font-size:36px}.closed-card p{margin:10px 0 0;color:var(--muted)}
.theme-toggle,.quit-toggle{position:relative;width:38px;height:38px;border:1px solid var(--line);background:var(--surface);color:var(--muted);backdrop-filter:blur(18px) saturate(150%)}
.theme-toggle .icon{grid-area:1/1;width:17px;height:17px;transition:opacity var(--theme-duration) var(--ease-out),transform var(--theme-duration) var(--ease-out)}
.theme-toggle .sun{opacity:0;transform:rotate(-24deg) scale(.82)}
html[data-theme="dark"] .theme-toggle .moon{opacity:0;transform:rotate(24deg) scale(.82)}
html[data-theme="dark"] .theme-toggle .sun{opacity:1;transform:rotate(0) scale(1)}
.layout{display:grid;grid-template-columns:282px minmax(0,1fr);gap:20px;align-items:start}
.sidebar{position:sticky;top:22px;max-height:calc(100vh - 44px);overflow:auto;padding:15px 12px 12px;border:1px solid var(--line);
  border-radius:24px;background:var(--surface);backdrop-filter:blur(24px) saturate(160%);box-shadow:var(--shadow);scrollbar-width:thin}
.sidebar-heading{display:flex;align-items:center;justify-content:space-between;padding:2px 10px 12px;color:var(--muted);font-size:12px;font-weight:650}
.tool-count{display:grid;place-items:center;min-width:24px;height:22px;padding:0 7px;border-radius:999px;background:var(--accent-soft);color:var(--text);font-size:11px}
.nav-group+.nav-group{margin-top:17px;padding-top:15px;border-top:1px solid var(--line)}
.nav-label{margin:0 10px 7px;color:var(--muted);font-size:10.5px;font-weight:700;letter-spacing:.085em;text-transform:uppercase}
.tool-list{display:grid;gap:3px}
.tool-button{display:grid;grid-template-columns:34px minmax(0,1fr) 14px;align-items:center;gap:10px;width:100%;min-height:48px;padding:7px 9px;
  border:1px solid transparent;border-radius:13px;background:transparent;text-align:left;color:var(--text)}
.tool-icon{display:grid;place-items:center;width:34px;height:34px;border-radius:10px;background:color-mix(in srgb,var(--text) 5%,transparent);color:var(--muted)}
.tool-icon .icon{width:18px;height:18px}
.tool-copy{min-width:0}
.tool-copy strong{display:block;font-size:13px;font-weight:620;line-height:1.3;letter-spacing:-.01em}
.tool-arrow{width:14px;height:14px;color:var(--accent);opacity:0;transform:translateX(-3px);transition:opacity 160ms ease,transform 160ms var(--ease-out)}
.tool-button[aria-current="true"]{border-color:color-mix(in srgb,var(--accent) 22%,transparent);background:var(--accent-soft);color:var(--text)}
.tool-button[aria-current="true"] .tool-icon{background:color-mix(in srgb,var(--accent) 12%,transparent);color:var(--accent)}
.tool-button[aria-current="true"] .tool-arrow{opacity:1;transform:translateX(0)}
.workspace{min-width:0}
.workspace-card{position:relative;overflow:hidden;padding:clamp(22px,3.3vw,42px);border:1px solid var(--line);border-radius:28px;background:var(--surface);
  backdrop-filter:blur(24px) saturate(150%);box-shadow:var(--shadow)}
.workspace-header{display:flex;align-items:flex-start;justify-content:space-between;gap:24px}
.eyebrow{margin-bottom:8px;color:var(--muted);font-size:11px;font-weight:720;letter-spacing:.09em;text-transform:uppercase}
h1{margin:0;max-width:720px;font:600 clamp(28px,3.4vw,40px)/1.06 Georgia,"Times New Roman",serif;letter-spacing:-.035em}
.tool-description{max-width:660px;margin:12px 0 0;color:var(--muted);font-size:14px;line-height:1.6}
.header-icon{display:grid;place-items:center;width:58px;height:58px;border:1px solid var(--line);border-radius:18px;background:var(--surface-solid);color:var(--accent);
  box-shadow:0 8px 24px rgba(0,0,0,.05);flex:none}
.header-icon .icon{width:27px;height:27px}
.dropzone{margin-top:30px;padding:42px 24px 34px;border:1.5px dashed var(--line-strong);border-radius:21px;background:color-mix(in srgb,var(--surface-solid) 58%,transparent);
  text-align:center;transition:border-color 180ms ease,background-color 180ms ease,transform 180ms var(--ease-out)}
.dropzone.over{border-color:var(--accent);background:var(--accent-soft);transform:scale(1.006)}
.drop-icon{display:grid;place-items:center;width:52px;height:52px;margin:0 auto 15px;border-radius:17px;background:var(--accent-soft);color:var(--accent)}
.drop-icon .icon{width:25px;height:25px}
.dropzone h2{margin:0 0 16px;font:600 18px/1.3 Georgia,"Times New Roman",serif;letter-spacing:-.015em}
.drop-formats{display:block;margin-top:13px;color:var(--muted);font:10.5px/1.5 "JetBrains Mono",ui-monospace,SFMono-Regular,Consolas,monospace;letter-spacing:.02em}
.primary,.secondary,.quiet{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:42px;padding:10px 17px;border-radius:12px;font-weight:620;font-size:13px;text-decoration:none}
.primary{border:1px solid transparent;background:var(--primary);color:#fff;box-shadow:0 7px 18px rgba(140,47,57,.20)}
.secondary{border:1px solid var(--line);background:var(--surface-solid);color:var(--text)}
.quiet{border:1px solid transparent;background:transparent;color:var(--text)}
.primary .icon,.secondary .icon,.quiet .icon{width:17px;height:17px}
.file-list{display:grid;gap:8px;margin-top:14px}
.file-row{display:grid;grid-template-columns:36px minmax(0,1fr) auto;align-items:center;gap:11px;padding:10px 12px;border:1px solid var(--line);border-radius:14px;background:var(--surface-solid)}
.file-row-icon{display:grid;place-items:center;width:36px;height:36px;border-radius:11px;background:var(--accent-soft);color:var(--accent)}
.file-row-icon .icon{width:18px;height:18px}
.file-name{min-width:0;font:500 12.5px/1.4 "JetBrains Mono",ui-monospace,SFMono-Regular,Consolas,monospace;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.file-meta{color:var(--muted);font:10.5px/1.4 "JetBrains Mono",ui-monospace,SFMono-Regular,Consolas,monospace;margin-top:2px}
.file-actions{display:flex;gap:3px}
.icon-button{display:grid;place-items:center;width:32px;height:32px;padding:0;border:0;border-radius:9px;background:transparent;color:var(--muted)}
.icon-button .icon{width:16px;height:16px}
.icon-button.danger{color:var(--danger)}
.tool-options{display:flex;flex-wrap:wrap;align-items:end;gap:14px;margin-top:18px;padding:16px;border:1px solid var(--line);border-radius:15px;background:color-mix(in srgb,var(--surface-solid) 64%,transparent)}
.field{display:grid;gap:6px;min-width:180px}
.field label{color:var(--muted);font-size:11px;font-weight:650}
.field input,.field select{min-height:40px;padding:9px 11px;border:1px solid var(--line);border-radius:10px;background:var(--surface-solid);color:var(--text)}
.field input::placeholder{color:var(--muted)}
.field-help{width:100%;color:var(--muted);font-size:11px}
.action-row{display:flex;align-items:center;flex-wrap:wrap;gap:10px;margin-top:20px}
.selection-hint{color:var(--muted);font-size:11.5px}
.status{margin-top:16px;padding:12px 14px;border:1px solid var(--line);border-radius:12px;background:var(--surface-solid);color:var(--muted);font-size:12.5px}
.status.error{border-color:color-mix(in srgb,var(--danger) 25%,transparent);background:var(--danger-soft);color:var(--danger)}
.status.success{border-color:color-mix(in srgb,var(--success) 24%,transparent);background:var(--success-soft);color:var(--success)}
.progress-card{margin-top:18px;padding:16px;border:1px solid var(--line);border-radius:15px;background:var(--surface-solid)}
.progress-heading{display:flex;align-items:center;justify-content:space-between;gap:12px;font-size:12.5px;font-weight:620}
.progress-heading span:last-child{color:var(--muted);font-size:11px;font-weight:400}
.progress-track{height:5px;margin-top:13px;overflow:hidden;border-radius:999px;background:color-mix(in srgb,var(--text) 8%,transparent)}
.progress-bar{width:34%;height:100%;border-radius:inherit;background:var(--accent);animation:indeterminate 1.15s linear infinite}
@keyframes indeterminate{from{transform:translateX(-110%)}to{transform:translateX(310%)}}
.result-card{margin-top:26px;padding-top:25px;border-top:1px solid var(--line)}
.result-top{display:flex;align-items:center;gap:13px}
.success-icon{display:grid;place-items:center;width:42px;height:42px;border-radius:14px;background:var(--success-soft);color:var(--success);flex:none}
.success-icon .icon{width:22px;height:22px}
.result-top h2{margin:0;font:600 18px/1.3 Georgia,"Times New Roman",serif;letter-spacing:-.015em}
.result-top p{margin:3px 0 0;color:var(--muted);font-size:12px}
.result-actions{display:flex;align-items:center;flex-wrap:wrap;gap:9px;margin-top:17px}
.note{margin-top:14px;padding:11px 13px;border:1px solid color-mix(in srgb,var(--accent) 14%,transparent);border-radius:12px;background:var(--accent-soft);color:var(--muted);font-size:12px;line-height:1.55}
.note ul{margin:6px 0 0;padding-left:18px}
.table-preview-head{display:flex;align-items:center;justify-content:space-between;gap:12px;margin:22px 0 9px;color:var(--muted);font-size:11px}
.table-preview-head strong{color:var(--text);font-size:12px;font-weight:650}
.wrap{overflow:auto;max-height:440px;border:1px solid var(--line);border-radius:14px;background:var(--surface-solid)}
table{border-collapse:separate;border-spacing:0;width:100%;min-width:520px;font-size:12px}
th,td{min-width:96px;padding:9px 11px;border-right:1px solid var(--line);border-bottom:1px solid var(--line);vertical-align:top;background:var(--surface-solid)}
th:first-child,td:first-child{position:sticky;left:0;z-index:2;min-width:34px;width:34px;text-align:center}
th{position:sticky;top:0;z-index:3;background:color-mix(in srgb,var(--accent) 12%,var(--surface-solid));color:var(--text);font-weight:650;text-align:left}
th:first-child{z-index:4;background:color-mix(in srgb,var(--accent) 18%,var(--surface-solid))}
tr:last-child td{border-bottom:0}th:last-child,td:last-child{border-right:0}
tr.dt td{position:sticky;top:37px;z-index:1;background:color-mix(in srgb,var(--text) 4%,var(--surface-solid));color:var(--muted);font-size:10px;text-align:center}
tr.dt td:first-child{z-index:2}
td[contenteditable]:focus,th[contenteditable]:focus{outline:2px solid var(--accent);outline-offset:-2px;background:var(--accent-soft)}
td.x{color:var(--muted);cursor:pointer}
.ai-controls{display:flex;align-items:center;flex-wrap:wrap;gap:8px;margin-left:auto}
.ai-controls select{min-height:38px;max-width:210px;padding:7px 10px;border:1px solid var(--line);border-radius:10px;background:var(--surface-solid);font-size:12px}
.ai-hint{color:var(--muted);font-size:10.5px}
.preview{display:block;max-width:100%;max-height:360px;margin-top:16px;border:1px solid var(--line);border-radius:14px;background:var(--surface-solid)}
@media(hover:hover) and (pointer:fine){
  .tool-button:hover{background:color-mix(in srgb,var(--text) 5%,transparent)}
  .tool-button[aria-current="true"]:hover{background:color-mix(in srgb,var(--accent) 18%,var(--surface-solid))}
  .icon-button:hover,.theme-toggle:hover,.quit-toggle:hover{background:color-mix(in srgb,var(--text) 7%,transparent);color:var(--text)}
  .icon-button.danger:hover{background:var(--danger-soft);color:var(--danger)}
  .primary:hover{background:var(--primary-hover)}
  .secondary:hover{border-color:var(--line-strong);background:color-mix(in srgb,var(--text) 4%,var(--surface-solid))}
  .quiet:hover{background:var(--accent-soft)}
}
@media(max-width:960px){
  .layout{grid-template-columns:1fr}
  .sidebar{position:static;max-height:none}
  .nav-group+.nav-group{margin-top:13px;padding-top:12px}
  .tool-list{grid-template-columns:repeat(2,minmax(0,1fr))}
}
@media(max-width:640px){
  .app-shell{padding-top:14px}
  .topbar{align-items:flex-start;margin-bottom:15px}
  .privacy-pill{padding:8px 10px;font-size:10.5px}
  .workspace-card{padding:21px 17px;border-radius:22px}
  .workspace-header{gap:12px}
  .header-icon{width:46px;height:46px;border-radius:14px}
  .header-icon .icon{width:22px;height:22px}
  h1{font-size:28px}
  .tool-description{font-size:13px}
  .dropzone{margin-top:23px;padding:32px 16px 27px}
  .tool-list{grid-template-columns:1fr 1fr}
  .tool-button{grid-template-columns:31px minmax(0,1fr);gap:8px;padding:7px}
  .tool-icon{width:31px;height:31px}
  .tool-arrow{display:none}
  .file-row{grid-template-columns:32px minmax(0,1fr) auto;padding:9px}
  .file-row-icon{width:32px;height:32px}
  .action-row{align-items:stretch}
  .action-row .primary,.action-row .secondary{flex:1}
  .selection-hint{width:100%}
  .ai-controls{width:100%;margin-left:0}
  .table-preview-head{align-items:flex-start;flex-direction:column;gap:3px}
}
@media(max-width:420px){
  .brand-tagline{display:none}
  .brand-mark,.brand-svg{width:42px;height:42px}
  .brand-name{font-size:19px}
  .topbar{gap:12px}.topbar-actions{gap:6px}.theme-toggle,.quit-toggle{width:34px;height:34px}
}
html.theme-changing,html.theme-changing *,html.theme-changing *::before,html.theme-changing *::after{
  transition-property:color,background-color,border-color,box-shadow,outline-color,fill,stroke,opacity,transform;
  transition-duration:var(--theme-duration);transition-timing-function:var(--ease-out)
}
@media(prefers-reduced-motion:reduce){
  *,*::before,*::after{scroll-behavior:auto!important;animation:none!important;transition-duration:.01ms!important}
  .progress-bar{width:100%;opacity:.55;transform:none}
  .dropzone.over{transform:none}
}
@media(prefers-reduced-transparency:reduce){
  .sidebar,.workspace-card,.privacy-pill{background:var(--surface-solid);backdrop-filter:none}
}
@media(prefers-contrast:more){
  .sidebar,.workspace-card,.dropzone,.file-row,.status,.progress-card,.note{border-color:var(--line-strong)}
}
</style>
</head>
<body>
<svg class="svg-sprite" aria-hidden="true" xmlns="http://www.w3.org/2000/svg">
  <symbol id="i-document" viewBox="0 0 24 24"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9Z"/><path d="M14 3v6h6M8 13h8M8 17h6"/></symbol>
  <symbol id="i-table" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M9 10v10M15 10v10"/></symbol>
  <symbol id="i-word" viewBox="0 0 24 24"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9Z"/><path d="M14 3v6h6M8 16l2-6 2 6 2-6 2 6"/></symbol>
  <symbol id="i-slides" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="13" rx="2"/><path d="M12 17v4M8 21h8M7 9h4M7 12h7"/></symbol>
  <symbol id="i-image" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="m21 15-5-5L5 21"/></symbol>
  <symbol id="i-text" viewBox="0 0 24 24"><path d="M5 5h14M5 10h14M5 15h10M5 20h7"/></symbol>
  <symbol id="i-csv" viewBox="0 0 24 24"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9Z"/><path d="M14 3v6h6M8 13h8M8 17h8M12 10v7m-2-2 2 2 2-2"/></symbol>
  <symbol id="i-code" viewBox="0 0 24 24"><path d="m8 7-5 5 5 5M16 7l5 5-5 5M14 4l-4 16"/></symbol>
  <symbol id="i-markdown" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M6 15V9l3 3 3-3v6M17 9v6m-2-2 2 2 2-2"/></symbol>
  <symbol id="i-files" viewBox="0 0 24 24"><path d="M8 3h8l4 4v12a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z"/><path d="M16 3v5h4M4 7v12a2 2 0 0 0 2 2M9 12h6M9 16h4"/></symbol>
  <symbol id="i-upload" viewBox="0 0 24 24"><path d="M12 16V4m-5 5 5-5 5 5M4 15v4a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-4"/></symbol>
  <symbol id="i-download" viewBox="0 0 24 24"><path d="M12 4v12m-5-5 5 5 5-5M4 19v1a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-1"/></symbol>
  <symbol id="i-lock" viewBox="0 0 24 24"><rect x="5" y="10" width="14" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3M12 14v3"/></symbol>
  <symbol id="i-moon" viewBox="0 0 24 24"><path d="M20.5 14.2A8.5 8.5 0 0 1 9.8 3.5 8.5 8.5 0 1 0 20.5 14.2Z"/></symbol>
  <symbol id="i-sun" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></symbol>
  <symbol id="i-power" viewBox="0 0 24 24"><path d="M12 2v10M5.6 5.6a9 9 0 1 0 12.8 0"/></symbol>
  <symbol id="i-check" viewBox="0 0 24 24"><path d="m5 12 4 4L19 6"/></symbol>
  <symbol id="i-x" viewBox="0 0 24 24"><path d="m6 6 12 12M18 6 6 18"/></symbol>
  <symbol id="i-arrow" viewBox="0 0 24 24"><path d="M5 12h14m-5-5 5 5-5 5"/></symbol>
  <symbol id="i-up" viewBox="0 0 24 24"><path d="m6 14 6-6 6 6"/></symbol>
  <symbol id="i-down" viewBox="0 0 24 24"><path d="m6 10 6 6 6-6"/></symbol>
  <symbol id="i-spark" viewBox="0 0 24 24"><path d="m12 3 1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8ZM19 16l.8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8Z"/></symbol>
</svg>
<div class="app-shell">
  <header class="topbar">
    <div class="brand">
      <div class="brand-mark" aria-hidden="true">
        <svg class="brand-svg brand-svg-light" viewBox="0 0 240 240"><rect width="240" height="240" rx="54" fill="#F4EDE0" stroke="#D9CDB5"/><rect x="10" y="10" width="220" height="220" rx="44" fill="none" stroke="#B08D57" stroke-width="1.5" opacity=".7"/><g transform="translate(-2,8)"><circle cx="120" cy="112" r="52" fill="none" stroke="#1B2540" stroke-width="18"/><path d="M130.3 122.3 151.5 123.7 184 176 131.7 143.5Z" fill="#8C2F39" stroke="#F4EDE0" stroke-width="5" stroke-linejoin="round"/><line x1="151" y1="143" x2="180" y2="172" stroke="#F4EDE0" stroke-width="2.5" stroke-linecap="round"/><circle cx="151" cy="143" r="4.5" fill="#F4EDE0"/></g></svg>
        <svg class="brand-svg brand-svg-dark" viewBox="0 0 240 240"><rect width="240" height="240" rx="54" fill="#1B2540"/><rect x="10" y="10" width="220" height="220" rx="44" fill="none" stroke="#B08D57" stroke-width="1.5" opacity=".6"/><g transform="translate(-2,8)"><circle cx="120" cy="112" r="52" fill="none" stroke="#F4EDE0" stroke-width="18"/><path d="M130.3 122.3 151.5 123.7 184 176 131.7 143.5Z" fill="#C9A15F" stroke="#1B2540" stroke-width="5" stroke-linejoin="round"/><line x1="151" y1="143" x2="180" y2="172" stroke="#1B2540" stroke-width="2.5" stroke-linecap="round"/><circle cx="151" cy="143" r="4.5" fill="#1B2540"/></g></svg>
      </div>
      <div><span class="brand-name">Qilvestoir</span><span class="brand-tagline">Same words. New clothes.</span></div>
    </div>
    <div class="topbar-actions">
      <button type="button" class="icon-button theme-toggle" id="themeToggle" aria-label="Switch to dark mode" title="Switch to dark mode"><svg class="icon moon" aria-hidden="true"><use href="#i-moon"></use></svg><svg class="icon sun" aria-hidden="true"><use href="#i-sun"></use></svg></button>
      <div class="privacy-pill" aria-label="Private: files stay on this device"><svg class="icon" aria-hidden="true"><use href="#i-lock"></use></svg><strong>Private</strong></div>
      <button type="button" class="icon-button quit-toggle" id="quitButton" aria-label="Quit Qilvestoir" title="Quit Qilvestoir"><svg class="icon" aria-hidden="true"><use href="#i-power"></use></svg></button>
    </div>
  </header>
  <div class="layout">
    <aside class="sidebar">
      <div class="sidebar-heading"><span>Tools</span><span class="tool-count" id="toolCount">15</span></div>
      <nav id="toolNav" aria-label="Conversion tools"></nav>
    </aside>
    <main class="workspace" id="workspace">
      <section class="workspace-card" aria-labelledby="toolTitle">
        <header class="workspace-header">
          <div><div class="eyebrow" id="toolGroup"></div><h1 id="toolTitle"></h1><p class="tool-description" id="toolDescription"></p></div>
          <div class="header-icon" id="headerIcon" aria-hidden="true"></div>
        </header>
        <div class="dropzone" id="dropzone">
          <div class="drop-icon"><svg class="icon"><use href="#i-upload"></use></svg></div>
          <h2 id="dropTitle"></h2>
          <button type="button" class="secondary" id="chooseFiles">Choose files</button>
          <span class="drop-formats" id="dropFormats"></span>
        </div>
        <input id="fileInput" type="file" hidden>
        <div class="file-list" id="fileList" hidden></div>
        <div class="tool-options" id="toolOptions" hidden></div>
        <div class="action-row">
          <button type="button" class="primary" id="runButton" disabled>Convert</button>
          <button type="button" class="secondary" id="cancelButton" hidden>Cancel</button>
          <span class="selection-hint" id="selectionHint">Choose a file to continue</span>
        </div>
        <div class="status" id="status" role="status" aria-live="polite" hidden></div>
        <div class="progress-card" id="progress" hidden>
          <div class="progress-heading"><span id="progressLabel">Transcribing…</span></div>
          <div class="progress-track"><div class="progress-bar"></div></div>
        </div>
        <section class="result-card" id="tableResult" hidden aria-labelledby="tableResultTitle">
          <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="tableResultTitle">Fair copy ready</h2><p id="tableMeta"></p></div></div>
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
          <div class="result-top"><div class="success-icon"><svg class="icon"><use href="#i-check"></use></svg></div><div><h2 id="fileResultTitle">Done. Your copy is on the desk.</h2><p id="fileMeta"></p></div></div>
          <div class="note" id="fileNote" hidden></div>
          <img class="preview" id="preview" alt="Converted page preview" hidden>
          <div class="result-actions"><a class="primary" id="downloadFile" download><svg class="icon"><use href="#i-download"></use></svg><span id="downloadLabel">Download file</span></a><button type="button" class="quiet" id="startOverFile">Transcribe another</button></div>
        </section>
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
  {id:"from-pdf",label:"Convert from PDF"},
  {id:"create-pdf",label:"Create PDF"},
  {id:"tools",label:"PDF tools"}
];
const TOOLS={
  xlsx:{group:"from-pdf",name:"Excel",title:"PDF to Excel",icon:"table",accept:".pdf,.png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff",formats:"PDF, PNG, JPG, WEBP, BMP, TIFF",drop:"Drop PDF or image",description:"Extract tables into editable Excel.",action:"Extract table"},
  docx:{group:"from-pdf",name:"Word",title:"PDF to Word",icon:"word",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Create an editable Word document.",action:"Convert to Word"},
  pptx:{group:"from-pdf",name:"PowerPoint",title:"PDF to PowerPoint",icon:"slides",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"One widescreen slide per page.",action:"Convert to PowerPoint"},
  jpeg:{group:"from-pdf",name:"JPEG",title:"PDF to JPEG",icon:"image",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Render pages as JPG images.",action:"Convert to JPEG",options:"dpi"},
  png:{group:"from-pdf",name:"PNG",title:"PDF to PNG",icon:"image",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Render pages as lossless PNGs.",action:"Convert to PNG",options:"dpi"},
  text:{group:"from-pdf",name:"Text",title:"PDF to Text",icon:"text",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Extract text, with OCR for scans.",action:"Extract text"},
  csv:{group:"from-pdf",name:"CSV",title:"PDF to CSV",icon:"csv",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Export table data as UTF-8 CSV.",action:"Extract CSV"},
  html:{group:"from-pdf",name:"HTML",title:"PDF to HTML",icon:"code",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Create a standalone HTML page.",action:"Convert to HTML"},
  markdown:{group:"from-pdf",name:"Markdown",title:"PDF to Markdown",icon:"markdown",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Export text with page headings.",action:"Convert to Markdown"},
  imagesPdf:{group:"create-pdf",name:"Images",title:"Images to PDF",icon:"image",accept:".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff",formats:"PNG, JPG, WEBP, BMP, TIFF",drop:"Drop images",description:"Combine images into one PDF.",action:"Create PDF",multiple:true,minFiles:1},
  wordPdf:{group:"create-pdf",name:"Word",title:"Word to PDF",icon:"word",accept:".docx",formats:"DOCX",drop:"Drop Word document",description:"Convert DOCX files locally.",action:"Convert to PDF"},
  excelPdf:{group:"create-pdf",name:"Excel",title:"Excel to PDF",icon:"table",accept:".xlsx",formats:"XLSX",drop:"Drop Excel workbook",description:"Create printable workbook tables.",action:"Convert to PDF"},
  merge:{group:"tools",name:"Merge",title:"Merge PDFs",icon:"files",accept:".pdf",formats:"PDF",drop:"Drop PDFs",description:"Combine PDFs in your chosen order.",action:"Merge PDFs",multiple:true,minFiles:2},
  extract:{group:"tools",name:"Extract pages",title:"Extract PDF Pages",icon:"document",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Keep only the pages you choose.",action:"Extract pages",options:"pages"},
  rotate:{group:"tools",name:"Rotate",title:"Rotate PDF Pages",icon:"document",accept:".pdf",formats:"PDF",drop:"Drop PDF",description:"Turn every page clockwise.",action:"Rotate PDF",options:"rotation"}
};
const nav=$("#toolNav"),fileInput=$("#fileInput"),dropzone=$("#dropzone");
let currentTool="xlsx",files=[],controller=null,busy=false,outUrl=null,tableSource="table",operationId=0;
const icon=name=>`<svg class="icon" aria-hidden="true"><use href="#i-${name}"></use></svg>`;
const formatBytes=bytes=>{if(bytes<1024)return `${bytes} B`;if(bytes<1048576)return `${(bytes/1024).toFixed(1)} KB`;return `${(bytes/1048576).toFixed(1)} MB`};
const stem=name=>name.replace(/\.[^.]+$/,"")||"document";

nav.innerHTML=GROUPS.map(group=>`<section class="nav-group"><h2 class="nav-label">${group.label}</h2><div class="tool-list">${Object.entries(TOOLS).filter(([,tool])=>tool.group===group.id).map(([id,tool])=>`<button type="button" class="tool-button" data-tool="${id}" aria-controls="workspace"><span class="tool-icon">${icon(tool.icon)}</span><span class="tool-copy"><strong>${tool.name}</strong></span><svg class="icon tool-arrow" aria-hidden="true"><use href="#i-arrow"></use></svg></button>`).join("")}</div></section>`).join("");
$("#toolCount").textContent=Object.keys(TOOLS).length;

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
  nav.querySelectorAll("[data-tool]").forEach(button=>button.setAttribute("aria-current",String(button.dataset.tool===id)));
  $("#toolGroup").textContent=group.label;$("#toolTitle").textContent=tool.title;$("#toolDescription").textContent=tool.description;
  $("#headerIcon").innerHTML=icon(tool.icon);$("#dropTitle").textContent=tool.multiple?"Lay your files on the desk":"Lay your document on the desk";
  $("#dropFormats").textContent=tool.formats;$("#runButton").textContent=tool.action;
  $("#chooseFiles").textContent=tool.multiple?"Choose files":"Choose file";
  fileInput.accept=tool.accept;fileInput.multiple=Boolean(tool.multiple);
  const options=$("#toolOptions");options.hidden=!tool.options;
  if(tool.options==="dpi")options.innerHTML='<div class="field"><label for="dpi">Resolution</label><select id="dpi"><option value="100">100 dpi</option><option value="150" selected>150 dpi</option><option value="200">200 dpi</option><option value="300">300 dpi</option></select></div>';
  else if(tool.options==="pages")options.innerHTML='<div class="field"><label for="pages">Pages</label><input id="pages" inputmode="numeric" placeholder="1-3, 5, 8-10" autocomplete="off"></div>';
  else if(tool.options==="rotation")options.innerHTML='<div class="field"><label for="rotation">Rotation</label><select id="rotation"><option value="90">90°</option><option value="180">180°</option><option value="270">270°</option></select></div>';
  history.replaceState(null,"",`#${id}`);document.title=`${tool.title} — Qilvestoir`;renderFiles();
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
  if(rejected.length)setStatus(`The ink smudged. Check ${rejected.join(", ")}.`,"error");
  else setStatus();renderFiles();
}
function renderFiles(){
  const list=$("#fileList"),tool=TOOLS[currentTool];list.innerHTML="";list.hidden=files.length===0;
  files.forEach((file,index)=>{
    const row=document.createElement("div");row.className="file-row";
    const badge=document.createElement("div");badge.className="file-row-icon";badge.innerHTML=icon(tool.icon);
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
  $("#selectionHint").textContent=!files.length?"No file selected":!enough?`Add ${(tool.minFiles||1)-files.length} more`:`${files.length} ${files.length===1?"file":"files"} ready`;
}
function beginBusy(label,keepResults=false){
  const operation=++operationId;if(controller)controller.abort();controller=new AbortController();busy=true;
  $("#runButton").disabled=true;$("#cancelButton").hidden=false;$("#chooseFiles").disabled=true;fileInput.disabled=true;
  $("#progressLabel").textContent=label;$("#progress").hidden=false;if(!keepResults){$("#tableResult").hidden=true;$("#fileResult").hidden=true}setStatus();renderFiles();
  return operation;
}
function endBusy(operation){
  if(operation!==operationId)return;
  busy=false;controller=null;$("#cancelButton").hidden=true;$("#chooseFiles").disabled=false;fileInput.disabled=false;$("#progress").hidden=true;renderFiles();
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
  const extensions={docx:"docx",pptx:"pptx",jpeg:blobType==="application/zip"?"jpeg.zip":"jpg",png:blobType==="application/zip"?"png.zip":"png",text:"txt",csv:"csv",html:"html",markdown:"md",wordPdf:"pdf",excelPdf:"pdf",extract:"pages.pdf",rotate:"rotated.pdf"};
  return `${base}.${extensions[currentTool]||"pdf"}`;
}
function showFileResult(blob,filename,method,pages,sourceName="document"){
  if(outUrl)URL.revokeObjectURL(outUrl);outUrl=URL.createObjectURL(blob);
  const tool=TOOLS[currentTool];filename=filename||fallbackName(tool,blob.type,sourceName);
  $("#downloadFile").href=outUrl;$("#downloadFile").download=filename;$("#downloadLabel").textContent=`Download ${filename}`;
  const unit=currentTool==="pptx"?"slide":"page",count=pages?` · ${pages} ${Number(pages)===1?unit:`${unit}s`}`:"";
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
async function runTool(){
  if(busy)return;const tool=TOOLS[currentTool];
  if(files.length<(tool.minFiles||1)){setStatus(`Choose at least ${tool.minFiles||1} ${tool.minFiles===2?"PDF files":"file"} first.`,"error");return}
  if(tool.options==="pages"&&!$("#pages").value.trim()){setStatus("Enter the pages you want to keep, such as 1-3,5.","error");$("#pages").focus();return}
  const sourceFiles=[...files],sourceName=sourceFiles[0]?.name||"document";
  const operation=beginBusy("Transcribing…");
  try{
    if(currentTool==="xlsx"){
      const payload=await request("/api/convert",{method:"POST",headers:{"X-Filename":encodeURIComponent(sourceName)},body:sourceFiles[0]});
      if(operation!==operationId)return;renderTable(payload,sourceName);
    }else{
      let body,headers={};
      if(tool.multiple){const form=new FormData();sourceFiles.forEach(file=>form.append("files",file,file.name));body=form}
      else{body=sourceFiles[0];headers["X-Filename"]=encodeURIComponent(sourceName)}
      if(tool.options==="dpi")headers["X-Dpi"]=$("#dpi").value;
      if(tool.options==="pages")headers["X-Pages"]=encodeURIComponent($("#pages").value.trim());
      if(tool.options==="rotation")headers["X-Rotation"]=$("#rotation").value;
      const endpoints={docx:"/api/docx",pptx:"/api/pptx",jpeg:"/api/jpeg",png:"/api/png",text:"/api/text",csv:"/api/csv",html:"/api/html",markdown:"/api/markdown",imagesPdf:"/api/images-to-pdf",wordPdf:"/api/docx-to-pdf",excelPdf:"/api/xlsx-to-pdf",merge:"/api/merge-pdf",extract:"/api/extract-pdf",rotate:"/api/rotate-pdf"};
      const response=await request(endpoints[currentTool],{method:"POST",headers,body});
      if(operation!==operationId)return;const blob=await response.blob();
      if(operation!==operationId)return;
      let filename=response.headers.get("X-Filename");if(filename)filename=decodeURIComponent(filename);
      showFileResult(blob,filename,response.headers.get("X-Method"),response.headers.get("X-Pages"),sourceName);
    }
  }catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message||"The conversion failed.","error")}
  finally{endBusy(operation)}
}
async function downloadTable(){
  if(busy)return;const operation=beginBusy("Preparing your fair copy…",true);
  try{const response=await request("/api/xlsx",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(collect())});if(operation!==operationId)return;const blob=await response.blob();if(operation!==operationId)return;const url=URL.createObjectURL(blob),link=document.createElement("a");link.href=url;link.download=`${tableSource}.xlsx`;link.click();setTimeout(()=>URL.revokeObjectURL(url),1000)}
  catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message,"error")}finally{endBusy(operation)}
}
async function rereadWithAi(){
  if(busy)return;const operation=beginBusy("Transcribing with local AI…");
  try{const payload=await request("/api/ai",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:$("#model").value})});if(operation!==operationId)return;renderTable(payload)}
  catch(error){if(operation===operationId&&error.name!=="AbortError")setStatus(error.message,"error")}finally{endBusy(operation)}
}
nav.addEventListener("click",event=>{const button=event.target.closest("[data-tool]");if(button)setTool(button.dataset.tool)});
nav.addEventListener("keydown",event=>{if(!["ArrowDown","ArrowRight","ArrowUp","ArrowLeft","Home","End"].includes(event.key))return;event.preventDefault();document.body.dataset.input="keyboard";const buttons=[...nav.querySelectorAll("[data-tool]")],index=buttons.indexOf(document.activeElement);let next=index;if(event.key==="Home")next=0;else if(event.key==="End")next=buttons.length-1;else next=(index+(event.key==="ArrowDown"||event.key==="ArrowRight"?1:-1)+buttons.length)%buttons.length;buttons[next].focus()});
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
window.addEventListener("hashchange",()=>{const id=location.hash.slice(1);if(TOOLS[id]&&id!==currentTool)setTool(id)});
fetch("/api/status").then(response=>response.json()).then(status=>{const models=status.ollama||[];if(models.length){const select=$("#model");select.innerHTML="";models.forEach(name=>select.append(new Option(name,name)));select.hidden=false;$("#aiButton").hidden=false}else $("#aiHint").textContent="Ollama not running";}).catch(()=>{});
const initial=location.hash.slice(1);setTool(TOOLS[initial]?initial:"xlsx");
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

    def do_GET(self):
        if self.path == "/":
            self._send(200, PAGE.encode(), "text/html; charset=utf-8", {"Cache-Control": "no-store"})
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
                if self.headers.get("X-Qilvestoir-Quit") != "1":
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
                    f"{output_stem(name)}.pdf", "Basic Word layout with paragraphs and tables"))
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
            elif self.path == "/api/ai":
                self._json(ai_reread(json.loads(self._body())["model"]))
            elif self.path == "/api/xlsx":
                data = json.loads(self._body())
                self._send(200, build_xlsx(data["columns"], data["rows"], set(data["date_cols"])), XLSX_MIME)
            else:
                self._send(404, b"not found", "text/plain")
        except RequestError as error:
            self._json({"error": str(error)}, error.status)
        except Exception as error:
            self._json({"error": f"{type(error).__name__}: {error}" if not isinstance(error, RuntimeError) else str(error)}, 400)


def main():
    try:
        import pdfplumber, openpyxl  # noqa
    except ImportError:
        sys.exit("Missing packages. Run:  pip install -r requirements.txt")
    url = f"http://127.0.0.1:{PORT}"
    try:
        srv = AppServer(("127.0.0.1", PORT), Handler)  # local only
    except OSError:  # already running: just open the existing page
        print(f"Already running at {url}; opening it.")
        if os.environ.get("QILVESTOIR_NO_BROWSER") != "1":
            webbrowser.open(url)
        return
    print(f"Qilvestoir is running at {url}  (Ctrl+C to stop)")
    if os.environ.get("QILVESTOIR_NO_BROWSER") != "1":
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.stop()
        srv.server_close()
    print("Lamp out. Nothing was kept.")


if __name__ == "__main__":
    main()
