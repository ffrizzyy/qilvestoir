#!/usr/bin/env python3
"""
pdf_converter_app.py - free, local PDF converter (Excel, Word, JPEG) with a drag-and-drop browser page.

Everything runs on your own computer. Nothing is uploaded anywhere.

SETUP (once)
    pip install pdfplumber openpyxl
    pip install rapidocr-onnxruntime     # only needed for scanned PDFs / photos (OCR)
    pip install pdf2docx                 # PDF -> Word with the best layout (a basic text-only fallback is built in)
    # optional "local AI" re-read for messy files (free): install Ollama from https://ollama.com, then
    #   ollama pull qwen2.5:3b            # ~2 GB, fine for 8 GB RAM

RUN
    python pdf_converter_app.py               # opens http://127.0.0.1:8765 in your browser

THREE TABS
    PDF -> Excel   PDF -> Word (.docx)   PDF -> JPEG (one page = .jpg, several pages = .zip)

HOW PDF -> EXCEL WORKS (tries in this order)
    1. PDF has ruled tables      -> read them directly (fast, most accurate)
    2. PDF has text but no lines -> rebuild columns from word positions
    3. Scan / photo              -> OCR (rapidocr), then rebuild columns from positions
    + Dates are detected and turned into real Excel dates.
    + Optional button: re-read with a local AI model (Ollama) for hard cases.
    + You can edit every cell in the preview before downloading.
"""
import io, json, os, re, shutil, sys, tempfile, threading, urllib.request, webbrowser, zipfile
from collections import Counter
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from statistics import median
from urllib.parse import unquote

PORT = int(os.environ.get("PORT", 8765))
OLLAMA = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434")
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff")
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
STATE = {}  # last upload (single local user)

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
    base = re.sub(r"\.[^.]+$", "", filename) or "page"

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


def need_pdf(name):
    if not name.lower().endswith(".pdf"):
        raise RuntimeError("Please choose a PDF file for this conversion.")


# ----------------------------------------------------------------------------
# Web UI
# ----------------------------------------------------------------------------
PAGE = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>PDF Converter (local)</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f6f7f9;--card:#fff;--tx:#1b1f24;--mut:#5f6b7a;--line:#d8dde4;--acc:#1f4e78;--warn:#fff4d6;--warnb:#e6c25a}
@media (prefers-color-scheme:dark){:root{--bg:#14171b;--card:#1d2127;--tx:#e8ebef;--mut:#9aa6b4;--line:#323941;--acc:#5aa0d6;--warn:#3a3217;--warnb:#7a6420}}
*{box-sizing:border-box}body{margin:0;font:15px/1.5 system-ui,Segoe UI,Arial,sans-serif;background:var(--bg);color:var(--tx)}
main{max-width:1200px;margin:0 auto;padding:24px 16px 60px}
h1{font-size:22px;margin:0 0 4px}p.sub{margin:0 0 20px;color:var(--mut)}
#drop{border:2px dashed var(--line);border-radius:14px;background:var(--card);padding:40px 20px;text-align:center;cursor:pointer;transition:.15s}
#drop.over{border-color:var(--acc);background:rgba(90,160,214,.08)}
#drop b{font-size:17px}#drop span{display:block;color:var(--mut);margin-top:6px;font-size:13px}
#status{margin:16px 0;color:var(--mut)}#status.err{color:#c0392b}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px;margin-top:14px}
.bar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:10px}
button,select{font:inherit;padding:8px 14px;border-radius:8px;border:1px solid var(--line);background:var(--card);color:var(--tx);cursor:pointer}
button.pri{background:var(--acc);color:#fff;border-color:var(--acc)}button:disabled{opacity:.5;cursor:default}
.wrap{overflow:auto;max-height:62vh;border:1px solid var(--line);border-radius:8px}
table{border-collapse:collapse;width:100%;font-size:13px}
th,td{border:1px solid var(--line);padding:5px 8px;vertical-align:top;min-width:70px}
th{position:sticky;top:0;background:var(--acc);color:#fff;z-index:1}
tr.dt td{background:var(--card);text-align:center;color:var(--mut);font-size:12px;position:sticky;top:30px;z-index:1}
td[contenteditable]:focus,th[contenteditable]:focus{outline:2px solid var(--acc);outline-offset:-2px}
td.x{min-width:28px;text-align:center;color:var(--mut);cursor:pointer}td.x:hover{color:#c0392b}
.tabs{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}.tabs button.on{background:var(--acc);color:#fff;border-color:var(--acc)}
.opts{margin:-4px 0 12px;color:var(--mut);font-size:13px}.opts[hidden]{display:none}
#prev{max-width:100%;max-height:340px;border:1px solid var(--line);border-radius:8px;margin-top:12px;display:block}
#prev[hidden]{display:none}
.notes{background:var(--warn);border:1px solid var(--warnb);border-radius:8px;padding:8px 14px;margin-bottom:10px;font-size:13px}
.notes ul{margin:4px 0 0 18px;padding:0}.mut{color:var(--mut);font-size:13px}
</style></head><body><main>
<h1>PDF Converter</h1>
<p class="sub">Free and local. Your files never leave this computer.</p>
<div class="tabs" id="tabs">
  <button data-m="xlsx" class="on">PDF &rarr; Excel</button>
  <button data-m="docx">PDF &rarr; Word</button>
  <button data-m="jpeg">PDF &rarr; JPEG</button>
</div>
<div class="opts" id="jpegopts" hidden>Picture size: <select id="dpi"><option value="100">100 dpi (small file)</option><option value="150" selected>150 dpi (good for screens)</option><option value="200">200 dpi</option><option value="300">300 dpi (print quality)</option></select></div>
<div id="drop"><b id="droptitle"></b><span id="drophint"></span></div>
<input id="file" type="file" hidden>
<div id="status"></div>
<div id="result" hidden>
  <div class="card">
    <div class="bar">
      <button class="pri" id="dl">Download Excel</button>
      <span class="mut" id="method"></span>
      <span style="flex:1"></span>
      <select id="model" hidden></select>
      <button id="ai" hidden>Re-read with local AI</button>
      <span class="mut" id="aihint"></span>
    </div>
    <div id="notes"></div>
    <div class="wrap"><table id="tbl"></table></div>
    <p class="mut">Click any cell to edit it. Tick "date" under a header if that column holds dates. Click &times; to delete a row.</p>
  </div>
</div>
<div id="simple" class="card" hidden>
  <div class="bar"><button class="pri" id="dl2">Download</button><span class="mut" id="info"></span></div>
  <div class="mut" id="simplenote"></div>
  <img id="prev" alt="" hidden>
</div>
</main>
<script>
const $=s=>document.querySelector(s);let fname="result";
const drop=$("#drop"),fi=$("#file");
let mode="xlsx",lastFile=null,outUrl=null,outName="";
const MODES={xlsx:{t:"Drop a PDF or image here",h:"or click to choose a file (PDF, PNG, JPG)",a:".pdf,.png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff"},
  docx:{t:"Drop a PDF here to turn it into Word",h:"or click to choose a PDF file",a:".pdf"},
  jpeg:{t:"Drop a PDF here to turn it into JPEG pictures",h:"or click to choose a PDF file (several pages are saved in one ZIP)",a:".pdf"}};
function setMode(m){mode=m;lastFile=null;
  document.querySelectorAll("#tabs button").forEach(b=>b.classList.toggle("on",b.dataset.m===m));
  $("#droptitle").textContent=MODES[m].t;$("#drophint").textContent=MODES[m].h;fi.accept=MODES[m].a;
  $("#jpegopts").hidden=m!=="jpeg";$("#result").hidden=true;$("#simple").hidden=true;status("")}
document.querySelectorAll("#tabs button").forEach(b=>b.onclick=()=>setMode(b.dataset.m));
drop.onclick=()=>fi.click();
fi.onchange=()=>{if(fi.files[0])go(fi.files[0]);fi.value=""};
["dragenter","dragover"].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.add("over")}));
["dragleave","drop"].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.remove("over")}));
drop.addEventListener("drop",ev=>{const f=ev.dataTransfer.files[0];f&&go(f)});
function status(t,err){const s=$("#status");s.textContent=t;s.className=err?"err":""}
async function post(url,body,headers){
  const r=await fetch(url,{method:"POST",headers:headers||{},body});
  const ct=r.headers.get("content-type")||"";
  if(ct.includes("json")){const j=await r.json();if(j.error)throw new Error(j.error);return j}
  if(!r.ok)throw new Error("Server error");return r.blob()}
async function postBin(url,body,headers){
  const r=await fetch(url,{method:"POST",headers:headers||{},body});
  if((r.headers.get("content-type")||"").includes("json")){const j=await r.json();throw new Error(j.error||"Server error")}
  if(!r.ok)throw new Error("Server error");
  return {blob:await r.blob(),method:r.headers.get("X-Method")||"",pages:r.headers.get("X-Pages")||""}}
async function goSimple(file){
  lastFile=file;fname=file.name.replace(/\.[^.]+$/,"");$("#result").hidden=true;$("#simple").hidden=true;
  if(!/\.pdf$/i.test(file.name)){status("Please choose a PDF file for this conversion.",true);return}
  status("Converting "+file.name+" ... (big or scanned files can take a minute)");
  try{const h={"X-Filename":encodeURIComponent(file.name)};if(mode==="jpeg")h["X-Dpi"]=$("#dpi").value;
    const r=await postBin(mode==="docx"?"/api/docx":"/api/jpeg",file,h);showSimple(r);status("")}
  catch(e){status(e.message,true)}}
function showSimple(r){
  if(outUrl)URL.revokeObjectURL(outUrl);outUrl=URL.createObjectURL(r.blob);
  const isJpg=r.blob.type==="image/jpeg";
  outName=mode==="docx"?fname+".docx":(isJpg?fname+".jpg":fname+"_jpg.zip");
  const kb=Math.max(1,Math.round(r.blob.size/1024));
  $("#dl2").textContent="Download "+outName;
  $("#info").textContent=r.pages+" page"+(r.pages==="1"?"":"s")+"  |  "+(kb>1024?(kb/1024).toFixed(1)+" MB":kb+" KB");
  $("#simplenote").textContent=r.method?"Method: "+r.method:"";
  const im=$("#prev");im.hidden=!isJpg;if(isJpg)im.src=outUrl;
  $("#simple").hidden=false}
$("#dl2").onclick=()=>{const a=document.createElement("a");a.href=outUrl;a.download=outName;a.click()};
$("#dpi").onchange=()=>{if(mode==="jpeg"&&lastFile)goSimple(lastFile)};
async function go(file){
  if(mode!=="xlsx")return goSimple(file);
  fname=file.name.replace(/\.[^.]+$/,"");$("#result").hidden=true;
  status("Reading "+file.name+" ... (scans and big files can take a minute)");
  try{const j=await post("/api/convert",file,{"X-Filename":encodeURIComponent(file.name)});render(j);status("")}
  catch(e){status(e.message,true)}}
function render(j){
  $("#result").hidden=false;$("#method").textContent="Method: "+j.method+"  |  "+j.rows.length+" rows";
  const n=$("#notes");n.innerHTML="";
  if(j.notes.length){const d=document.createElement("div");d.className="notes";d.append("Please check:");
    const u=document.createElement("ul");j.notes.slice(0,12).forEach(t=>{const l=document.createElement("li");l.textContent=t;u.append(l)});
    if(j.notes.length>12){const l=document.createElement("li");l.textContent="... and "+(j.notes.length-12)+" more";u.append(l)}
    d.append(u);n.append(d)}
  const t=$("#tbl");t.innerHTML="";
  const h=t.insertRow();h.insertCell().outerHTML="<th></th>";
  j.columns.forEach(c=>{const th=document.createElement("th");th.contentEditable=true;th.textContent=c;h.append(th)});
  const dr=t.insertRow();dr.className="dt";dr.insertCell();
  j.columns.forEach((c,i)=>{const td=dr.insertCell();const l=document.createElement("label");
    const cb=document.createElement("input");cb.type="checkbox";cb.checked=j.date_cols.includes(i);
    l.append(cb," date");td.append(l)});
  j.rows.forEach(r=>{const tr=t.insertRow();const x=tr.insertCell();x.className="x";x.textContent="\u00d7";x.onclick=()=>tr.remove();
    r.forEach(v=>{const td=tr.insertCell();td.contentEditable=true;td.textContent=v})})}
function collect(){
  const t=$("#tbl");const rows=[...t.rows];
  const columns=[...rows[0].cells].slice(1).map(c=>c.textContent.trim());
  const date_cols=[...rows[1].cells].slice(1).map((c,i)=>c.querySelector("input").checked?i:-1).filter(i=>i>=0);
  const data=rows.slice(2).map(r=>[...r.cells].slice(1).map(c=>c.textContent.trim()));
  return {columns,rows:data,date_cols}}
$("#dl").onclick=async()=>{
  try{const b=await post("/api/xlsx",JSON.stringify(collect()),{"Content-Type":"application/json"});
    const a=document.createElement("a");a.href=URL.createObjectURL(b);a.download=fname+".xlsx";a.click()}
  catch(e){status(e.message,true)}};
$("#ai").onclick=async()=>{
  status("Local AI is reading... this can take a few minutes on a laptop.");$("#ai").disabled=true;
  try{const j=await post("/api/ai",JSON.stringify({model:$("#model").value}),{"Content-Type":"application/json"});render(j);status("")}
  catch(e){status(e.message,true)}$("#ai").disabled=false};
fetch("/api/status").then(r=>r.json()).then(s=>{
  if(s.ollama&&s.ollama.length){const m=$("#model");s.ollama.forEach(n=>m.append(new Option(n,n)));m.hidden=false;$("#ai").hidden=false}
  else $("#aihint").textContent="Optional local AI: install Ollama, run 'ollama pull qwen2.5:3b', then reload."});
setMode("xlsx");
</script></body></html>
"""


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
        return self.rfile.read(int(self.headers.get("Content-Length", 0)))

    def do_GET(self):
        if self.path == "/":
            self._send(200, PAGE.encode(), "text/html; charset=utf-8")
        elif self.path == "/api/status":
            self._json({"ollama": ollama_models()})
        else:
            self._send(404, b"not found", "text/plain")

    def do_POST(self):
        try:
            if self.path == "/api/convert":
                name = unquote(self.headers.get("X-Filename", "upload.pdf"))
                self._json(convert(self._body(), name))
            elif self.path == "/api/docx":
                name = unquote(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, method, pages = pdf_to_docx(self._body())
                self._send(200, out, DOCX_MIME, {"X-Method": method, "X-Pages": pages})
            elif self.path == "/api/jpeg":
                name = unquote(self.headers.get("X-Filename", "upload.pdf"))
                need_pdf(name)
                out, mime, pages = pdf_to_jpegs(self._body(), name, self.headers.get("X-Dpi", "150"))
                self._send(200, out, mime, {"X-Pages": pages})
            elif self.path == "/api/ai":
                self._json(ai_reread(json.loads(self._body())["model"]))
            elif self.path == "/api/xlsx":
                d = json.loads(self._body())
                self._send(200, build_xlsx(d["columns"], d["rows"], set(d["date_cols"])),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                self._send(404, b"not found", "text/plain")
        except Exception as e:  # shown to the user in the page
            self._json({"error": f"{type(e).__name__}: {e}" if not isinstance(e, RuntimeError) else str(e)}, 400)


def main():
    try:
        import pdfplumber, openpyxl  # noqa
    except ImportError:
        sys.exit("Missing packages. Run:  pip install pdfplumber openpyxl")
    url = f"http://127.0.0.1:{PORT}"
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)  # local only
    except OSError:  # already running: just open the existing page
        print(f"Already running at {url}; opening it.")
        webbrowser.open(url)
        return
    print(f"PDF Converter is running at {url}  (Ctrl+C to stop)")
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
