import csv
import http.client
import io
import json
import signal
import sys
import threading
import time
import types
import os
import unicodedata
import wave
import unittest
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from datetime import datetime
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image
from pptx import Presentation
from pypdf import PdfReader
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

import pdf_converter_app as app


def make_pdf(lines=("Alpha", "Beta")):
    output = io.BytesIO()
    pdf = canvas.Canvas(output, pagesize=A4)
    for line in lines:
        pdf.setFont("Helvetica", 14)
        pdf.drawString(72, A4[1] - 72, line)
        pdf.showPage()
    pdf.save()
    return output.getvalue()


def make_docx():
    document = Document()
    document.add_heading("Quarterly report", level=0)
    document.add_paragraph("Local conversion keeps this text searchable.")
    table = document.add_table(rows=2, cols=2)
    for row, values in zip(table.rows, (("Team", "Count"), ("Design", "4"))):
        for cell, value in zip(row.cells, values):
            cell.text = value
    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def make_xlsx():
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Summary"
    worksheet.append(["Team", "Count"])
    worksheet.append(["Design", 42])
    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def make_png(color):
    output = io.BytesIO()
    Image.new("RGB", (80, 60), color).save(output, "PNG")
    return output.getvalue()


def multipart_body(files):
    boundary = "----PDFConverterTestBoundary"
    chunks = []
    for filename, data in files:
        chunks.extend([
            f"--{boundary}\r\n".encode(),
            f'Content-Disposition: form-data; name="files"; filename="{filename}"\r\n'.encode(),
            b"Content-Type: application/octet-stream\r\n\r\n",
            data,
            b"\r\n",
        ])
    chunks.append(f"--{boundary}--\r\n".encode())
    return b"".join(chunks), f"multipart/form-data; boundary={boundary}"


def die_like_out_of_memory(*_arguments):  # at module level so a new process can import it
    os.kill(os.getpid(), signal.SIGKILL)


class DateTests(unittest.TestCase):
    def test_parse_supported_date_formats(self):
        self.assertEqual(app.parse_date_str("2026-11-27"), ("iso", 2026, 11, 27))
        self.assertEqual(app.parse_date_str("11/27/2026"), ("num", 11, 27, 2026))
        self.assertEqual(app.parse_date_str("27 Nov 2026"), ("dmon", 27, 11, 2026))
        self.assertIsNone(app.parse_date_str("not a date"))

    def test_month_first_dates_become_iso_dates(self):
        rows = [["11/13/2026", "Alpha"], ["12/01/2026", "Beta"]]
        notes = []

        self.assertEqual(app.convert_dates(["Date", "Name"], rows, notes), [0])
        self.assertEqual(rows[0][0], "2026-11-13")
        self.assertEqual(rows[1][0], "2026-12-01")
        self.assertFalse(any("ambiguous" in note for note in notes))

    def test_day_first_is_inferred_from_the_whole_table(self):
        rows = [["13/11/2026", "Alpha"], ["12/01/2026", "Beta"]]

        app.convert_dates(["Date", "Name"], rows, [])

        self.assertEqual(rows[0][0], "2026-11-13")
        self.assertEqual(rows[1][0], "2026-01-12")

    def test_ambiguous_dates_are_reported(self):
        rows = [["05/08/2026", "Alpha"], ["06/09/2026", "Beta"]]
        notes = []

        app.convert_dates(["Date", "Name"], rows, notes)

        self.assertEqual(rows[0][0], "2026-05-08")
        self.assertEqual(rows[1][0], "2026-06-09")
        self.assertTrue(any("ambiguous" in note for note in notes))

    def test_invalid_dates_remain_text_and_are_reported(self):
        rows = [["31/02/2026", "Alpha"], ["2026-11-27", "Beta"]]
        notes = []

        app.convert_dates(["Date", "Name"], rows, notes)

        self.assertEqual(rows[0][0], "31/02/2026")
        self.assertTrue(any("Row 1" in note for note in notes))


class PageRangeTests(unittest.TestCase):
    def test_page_ranges_are_normalized_and_deduplicated(self):
        self.assertEqual(app.parse_page_ranges("3-1, 2,3", 3), [0, 1, 2])

    def test_invalid_page_ranges_raise_friendly_errors(self):
        for spec in ("", "one", "1-", "0", "4", "1,,two"):
            with self.subTest(spec=spec), self.assertRaises(RuntimeError):
                app.parse_page_ranges(spec, 3)

    def test_safe_output_names_strip_paths_and_reserved_characters(self):
        self.assertEqual(app.safe_filename("../../Q1: report?.pdf"), "Q1_ report_.pdf")
        self.assertEqual(app.output_stem("../../Q1: report?.pdf"), "Q1_ report_")


class NewConversionTests(unittest.TestCase):
    def test_pdf_text_html_and_markdown_include_all_pages(self):
        data = make_pdf(("Hello <world>", "Second page"))

        text, text_method, text_pages = app.pdf_to_text(data)
        html, html_method, html_pages = app.pdf_to_html(data, "notes.pdf")
        markdown, markdown_method, markdown_pages = app.pdf_to_markdown(data, "notes.pdf")

        self.assertIn(b"--- Page 2 ---", text)
        self.assertIn(b"Second page", text)
        self.assertEqual((text_pages, html_pages, markdown_pages), (2, 2, 2))
        self.assertIn("PDF text extraction", (text_method, html_method, markdown_method))
        self.assertIn("Hello &lt;world&gt;", html.decode())
        self.assertNotIn("prefers-color-scheme:dark", html.decode())
        self.assertIn("# notes", markdown.decode())
        self.assertIn("## Page 2", markdown.decode())

    def test_pdf_to_png_returns_single_image_or_archive(self):
        single, mime, pages = app.pdf_to_pngs(make_pdf(("One page",)), "one.pdf", 72)
        self.assertEqual((mime, pages), ("image/png", 1))
        self.assertTrue(single.startswith(b"\x89PNG"))

        archive, mime, pages = app.pdf_to_pngs(make_pdf(), "many.pdf", 72)
        self.assertEqual((mime, pages), ("application/zip", 2))
        with zipfile.ZipFile(io.BytesIO(archive)) as bundle:
            self.assertEqual(bundle.namelist(), ["many_page-01.png", "many_page-02.png"])

    def test_pdf_to_pptx_creates_slides_and_speaker_notes(self):
        data, slides = app.pdf_to_pptx(make_pdf())
        presentation = Presentation(io.BytesIO(data))

        self.assertEqual(slides, 2)
        self.assertEqual(len(presentation.slides), 2)
        self.assertIn("Alpha", presentation.slides[0].notes_slide.notes_text_frame.text)

    def test_images_to_pdf_creates_one_page_per_image(self):
        data, pages = app.images_to_pdf([
            ("red.png", make_png("red")),
            ("blue.png", make_png("blue")),
        ])

        self.assertEqual(pages, 2)
        self.assertEqual(len(PdfReader(io.BytesIO(data)).pages), 2)

    def test_office_documents_convert_to_searchable_pdfs(self):
        word_pdf = app.docx_to_pdf(make_docx())
        excel_pdf = app.xlsx_to_pdf(make_xlsx())

        self.assertIn("Quarterly report", PdfReader(io.BytesIO(word_pdf)).pages[0].extract_text())
        self.assertIn("Design", PdfReader(io.BytesIO(excel_pdf)).pages[0].extract_text())
        self.assertIn("42", PdfReader(io.BytesIO(excel_pdf)).pages[0].extract_text())

    def test_office_pdfs_preserve_unicode_text(self):
        document = Document()
        document.add_paragraph("中文 مرحبا")
        output = io.BytesIO()
        document.save(output)

        pdf = app.docx_to_pdf(output.getvalue())
        text = PdfReader(io.BytesIO(pdf)).pages[0].extract_text()

        letters = unicodedata.normalize("NFKC", text)  # Arabic is stored as its joined letter shapes
        self.assertTrue(set("مرحبا").issubset(set(letters)))
        _, _, faces = app.pdf_font_faces()
        if any(ord("中") in glyphs for glyphs in faces.values()):
            self.assertIn("中文", text)

    def test_xlsx_to_pdf_handles_ragged_rows_and_uncached_formulas(self):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append(["Team", "Count"])
        worksheet.append(["Design"])
        worksheet.append(["Engineering", 4])
        worksheet.append(["=SUM(B2:B3)"])
        output = io.BytesIO()
        workbook.save(output)

        pdf = app.xlsx_to_pdf(output.getvalue())
        text = PdfReader(io.BytesIO(pdf)).pages[0].extract_text()

        self.assertIn("Design", text)
        self.assertIn("Engineering", text)
        self.assertIn("=SUM(B2:B3)", text)

    def test_merge_extract_and_rotate_pdfs(self):
        first = make_pdf(("First", "Second"))
        second = make_pdf(("Third", "Fourth"))

        merged, pages = app.merge_pdfs([("first.pdf", first), ("second.pdf", second)])
        self.assertEqual(pages, 4)
        self.assertEqual(len(PdfReader(io.BytesIO(merged)).pages), 4)

        extracted, pages = app.extract_pdf_pages(merged, "4,2-3")
        self.assertEqual(pages, 3)
        self.assertEqual(len(PdfReader(io.BytesIO(extracted)).pages), 3)

        rotated, pages = app.rotate_pdf(first, 90)
        self.assertEqual(pages, 2)
        self.assertEqual(PdfReader(io.BytesIO(rotated)).pages[0].rotation, 90)

    def test_csv_export_uses_utf8_bom(self):
        data = app.table_to_csv({"columns": ["Name", "Note"], "rows": [["Café", "a,b"]]})

        self.assertTrue(data.startswith(b"\xef\xbb\xbf"))
        self.assertEqual(data.decode("utf-8-sig").splitlines(), ['Name,Note', 'Café,"a,b"'])

    def test_csv_export_neutralizes_formula_text(self):
        data = app.table_to_csv({
            "columns": ["=Header", "Value"],
            "rows": [["=1+1", "-7"], ["+SUM(A1:A2)", "@command"], ["\t=cmd", "safe"]],
        })
        rows = list(csv.reader(io.StringIO(data.decode("utf-8-sig"))))

        self.assertEqual(rows[0], ["'=Header", "Value"])
        self.assertEqual(rows[1], ["'=1+1", "-7"])
        self.assertEqual(rows[2], ["'+SUM(A1:A2)", "'@command"])
        self.assertEqual(rows[3], ["'\t=cmd", "safe"])


class ExpandedConverterTests(unittest.TestCase):
    def test_pdf_to_tiff_keeps_all_frames(self):
        data, mime, pages = app.pdf_to_tiffs(make_pdf(), "many.pdf", 72)

        self.assertEqual((mime, pages), ("image/tiff", 2))
        with Image.open(io.BytesIO(data)) as image:
            self.assertEqual(image.format, "TIFF")
            self.assertEqual(image.n_frames, 2)

    def test_pdf_to_bmp_returns_image_or_archive(self):
        single, mime, pages = app.pdf_to_bmps(make_pdf(("One",)), "one.pdf", 72)
        self.assertEqual((mime, pages), ("image/bmp", 1))
        self.assertTrue(single.startswith(b"BM"))

        archive, mime, pages = app.pdf_to_bmps(make_pdf(), "many.pdf", 72)
        self.assertEqual((mime, pages), ("application/zip", 2))
        with zipfile.ZipFile(io.BytesIO(archive)) as bundle:
            self.assertEqual(bundle.namelist(), ["many_page-01.bmp", "many_page-02.bmp"])
            self.assertTrue(bundle.read(bundle.namelist()[0]).startswith(b"BM"))

    def test_pdf_to_json_contains_pages_and_metadata(self):
        data, pages = app.pdf_to_json(make_pdf(("Alpha", "Second page")), "report.pdf")
        payload = json.loads(data)

        self.assertEqual(pages, 2)
        self.assertEqual(payload["source"], "report.pdf")
        self.assertEqual(payload["page_count"], 2)
        self.assertIn("Alpha", payload["pages"][0]["text"])
        self.assertEqual(payload["pages"][1]["page"], 2)
        self.assertIn("tables", payload["pages"][0])
        self.assertIsInstance(payload["metadata"], dict)

    def test_text_markdown_and_html_create_searchable_pdfs(self):
        text_pdf = app.text_to_pdf("Hello from text\nمرحبا".encode(), "notes.txt")
        self.assertIn("Hello from text", PdfReader(io.BytesIO(text_pdf)).pages[0].extract_text())

        markdown_pdf = app.markdown_to_pdf(b"# Heading\n\n- First\n- Second\n", "notes.md")
        markdown_text = PdfReader(io.BytesIO(markdown_pdf)).pages[0].extract_text()
        self.assertIn("Heading", markdown_text)
        self.assertIn("First", markdown_text)

        html_pdf = app.html_to_pdf(
            b"<h1>HTML heading</h1><p>Body <strong>text</strong>.</p>",
            "notes.html",
        )
        html_text = PdfReader(io.BytesIO(html_pdf)).pages[0].extract_text()
        self.assertIn("HTML heading", html_text)
        self.assertIn("Body text", html_text)

    def test_html_pdf_never_fetches_remote_or_local_resources(self):
        source = b"""<h1>Offline</h1>
        <img src="http://127.0.0.1:9/secret.png">
        <img src="file:///etc/passwd">
        <style>@import url(https://example.test/style.css);</style>"""
        with patch("urllib.request.urlopen") as urlopen:
            data = app.html_to_pdf(source, "offline.html")

        self.assertTrue(data.startswith(b"%PDF"))
        urlopen.assert_not_called()
        self.assertEqual(app.offline_html_resource("https://example.test/a.png", ""), "")
        self.assertEqual(app.offline_html_resource("file:///etc/passwd", ""), "")

    def test_split_compress_watermark_and_number_pdfs(self):
        data = make_pdf(("Alpha", "Beta"))

        archive, pages = app.split_pdf(data, "report.pdf")
        self.assertEqual(pages, 2)
        with zipfile.ZipFile(io.BytesIO(archive)) as bundle:
            self.assertEqual(bundle.namelist(), ["report_page-01.pdf", "report_page-02.pdf"])
            self.assertEqual(len(PdfReader(io.BytesIO(bundle.read(bundle.namelist()[0]))).pages), 1)

        compressed, pages = app.compress_pdf(data)
        self.assertEqual(pages, 2)
        self.assertIn("Alpha", PdfReader(io.BytesIO(compressed)).pages[0].extract_text())

        watermarked, pages = app.watermark_pdf(data, "CONFIDENTIAL", 0.2, "medium")
        self.assertEqual(pages, 2)
        self.assertIn("CONFIDENTIAL", PdfReader(io.BytesIO(watermarked)).pages[0].extract_text())

        numbered, pages = app.number_pdf_pages(data, "right", 5)
        self.assertEqual(pages, 2)
        self.assertIn("5", PdfReader(io.BytesIO(numbered)).pages[0].extract_text())
        self.assertIn("6", PdfReader(io.BytesIO(numbered)).pages[1].extract_text())

    def test_compress_shrinks_picture_heavy_pdfs(self):
        from PIL import Image
        from reportlab.lib.utils import ImageReader
        from reportlab.pdfgen import canvas

        source = io.BytesIO()
        page = canvas.Canvas(source, pagesize=(300, 300))
        page.drawImage(ImageReader(Image.effect_noise((1500, 1500), 20).convert("RGB")), 0, 0, 300, 300)
        page.save()
        data = source.getvalue()

        strong, pages = app.compress_pdf(data, "strong")
        light, _ = app.compress_pdf(data, "light")
        self.assertEqual(pages, 1)
        self.assertLess(len(strong), len(light))
        self.assertLess(len(light), len(data) // 2)
        self.assertEqual(PdfReader(io.BytesIO(strong)).pages[0].images[0].image.size, (400, 400))
        with self.assertRaises(RuntimeError):
            app.compress_pdf(data, "extreme")

    def test_stamps_land_at_the_visible_bottom_of_rotated_and_offset_pages(self):
        import pypdfium2 as pdfium
        from pypdf import PdfWriter
        from pypdf.generic import RectangleObject
        from reportlab.pdfgen import canvas

        blank = io.BytesIO()
        page = canvas.Canvas(blank, pagesize=(300, 500))
        page.showPage()
        page.save()
        for rotation in (0, 90, 180, 270):
            for offset in (0, 700):
                writer = PdfWriter(clone_from=PdfReader(io.BytesIO(blank.getvalue())))
                writer.pages[0].mediabox = RectangleObject((offset, offset, offset + 300, offset + 500))
                if rotation:
                    writer.pages[0].rotate(rotation)
                source = io.BytesIO()
                writer.write(source)
                numbered, _ = app.number_pdf_pages(source.getvalue(), "center", 888)
                image = pdfium.PdfDocument(numbered)[0].render(scale=1).to_pil().convert("L")
                left, top, right, bottom = image.point(lambda v: 255 if v < 200 else 0).getbbox()
                with self.subTest(rotation=rotation, offset=offset):
                    self.assertGreater(top, image.height - 60)
                    self.assertAlmostEqual((left + right) / 2, image.width / 2, delta=4)
                    self.assertGreater(right - left, bottom - top)  # upright, not sideways

    def test_merge_and_rotate_keep_bookmarks(self):
        from pypdf import PdfWriter

        writer = PdfWriter(clone_from=PdfReader(io.BytesIO(make_pdf(("Alpha",)))))
        writer.add_outline_item(title="Chapter", page_number=0)
        source = io.BytesIO()
        writer.write(source)
        data = source.getvalue()

        merged, _ = app.merge_pdfs([("a.pdf", data), ("b.pdf", data)])
        rotated, _ = app.rotate_pdf(data, 90)
        self.assertEqual(len(PdfReader(io.BytesIO(merged)).outline), 2)
        self.assertEqual(len(PdfReader(io.BytesIO(rotated)).outline), 1)

    def test_multipage_tiff_keeps_every_page(self):
        from PIL import Image

        frames = [Image.new("RGB", (40, 40), color) for color in ("red", "green", "blue")]
        source = io.BytesIO()
        frames[0].save(source, "TIFF", save_all=True, append_images=frames[1:])
        files = [("scan.tiff", source.getvalue())]

        pdf, pages = app.images_to_pdf(files)
        self.assertEqual((pages, len(PdfReader(io.BytesIO(pdf)).pages)), (3, 3))
        archive, mime, count = app.convert_images(files, "png")
        self.assertEqual((mime, count), ("application/zip", 3))
        with zipfile.ZipFile(io.BytesIO(archive)) as bundle:
            self.assertEqual(bundle.namelist(), ["scan_page-01.png", "scan_page-02.png", "scan_page-03.png"])
        tiff, _, count = app.convert_images(files, "tiff")
        self.assertEqual((count, Image.open(io.BytesIO(tiff)).n_frames), (1, 3))

    def test_scanned_pages_in_a_mixed_pdf_are_read_with_ocr(self):
        from PIL import Image

        picture = io.BytesIO()
        Image.new("RGB", (200, 200), "white").save(picture, "PNG")
        scan, _ = app.images_to_pdf([("scan.png", picture.getvalue())])
        merged, _ = app.merge_pdfs([("a.pdf", make_pdf(("Alpha",))), ("b.pdf", scan)])
        with patch.object(app, "ocr_boxes", return_value=[(0, 50, 0, 10, "Scanned words")]) as ocr:
            texts, method = app.pdf_page_texts(merged)
        self.assertEqual(ocr.call_count, 1)
        self.assertIn("Alpha", texts[0])
        self.assertEqual(texts[1], "Scanned words")
        self.assertIn("OCR", method)

    def test_ai_reread_uses_only_the_file_sent_with_the_request(self):
        self.assertFalse(hasattr(app, "STATE"))  # no upload is kept between requests
        answer = {"columns": ["Name"], "rows": [["Ada"]]}
        with patch.object(app, "ollama_json", return_value=answer) as model:
            app.convert(make_pdf(("Somebody else's secret text, long enough",)), "other.pdf")
            table = app.ai_reread("tiny", make_pdf(("My own document with enough text",)), "mine.pdf")
            with self.assertRaises(RuntimeError):
                app.ai_reread("tiny", b"", "mine.pdf")
        prompt = model.call_args.args[1]
        self.assertIn("My own document", prompt)
        self.assertNotIn("secret", prompt)
        self.assertEqual(table["rows"], [["Ada"]])

    def test_locked_and_damaged_files_give_plain_errors(self):
        from pypdf import PdfWriter

        writer = PdfWriter(clone_from=PdfReader(io.BytesIO(make_pdf(("Alpha",)))))
        writer.encrypt("secret")
        locked = io.BytesIO()
        writer.write(locked)
        for convert in (app.compress_pdf, app.pdf_to_text, lambda data: app.pdf_to_pngs(data, "a.pdf", 100)):
            for data, expected in ((locked.getvalue(), "password-protected"), (b"not a pdf", "damaged")):
                with self.subTest(expected=expected):
                    try:
                        convert(data)
                    except Exception as error:
                        self.assertIn(expected, app.friendly_error(error))
                    else:
                        self.fail("expected an error")
        self.assertEqual(app.friendly_error(RuntimeError("Enter watermark text.")), "Enter watermark text.")

    def test_docx_to_pdf_keeps_formatting_lists_and_pictures(self):
        from PIL import Image

        picture = io.BytesIO()
        Image.new("RGB", (60, 40), "red").save(picture, "PNG")
        document = Document()
        paragraph = document.add_paragraph("plain ")
        paragraph.add_run("strong").bold = True
        document.add_paragraph("apples", style="List Bullet")
        document.add_paragraph("first", style="List Number")
        document.add_paragraph("second", style="List Number")
        document.add_picture(io.BytesIO(picture.getvalue()))
        source = io.BytesIO()
        document.save(source)

        page = PdfReader(io.BytesIO(app.docx_to_pdf(source.getvalue()))).pages[0]
        text = " ".join(page.extract_text().split())
        for expected in ("\u2022 apples", "1. first", "2. second", "plain strong"):
            self.assertIn(expected, text)
        self.assertEqual(len(page.images), 1)
        fonts = [str(font.get_object()["/BaseFont"]) for font in page["/Resources"]["/Font"].values()]
        self.assertTrue(any("Bold" in name for name in fonts), fonts)

    def test_wide_workbooks_continue_in_column_blocks(self):
        workbook = Workbook()
        workbook.active.append([f"column{index}" for index in range(40)])
        workbook.active.append(list(range(40)))
        source = io.BytesIO()
        workbook.save(source)

        reader = PdfReader(io.BytesIO(app.xlsx_to_pdf(source.getvalue())))
        text = "\n".join(page.extract_text() for page in reader.pages)
        for index in range(40):
            self.assertIn(f"column{index}", text)  # whole, not broken into fragments
        self.assertIn("Columns A to", text)

    def test_right_to_left_text_wraps_in_reading_order(self):
        first, second = "\u05d0\u05d1\u05d2", "\u05d3\u05d4\u05d5"
        lines, right_to_left = app.rtl_lines(f"{first} {second}", "Helvetica", 10, 1)
        self.assertTrue(right_to_left)
        self.assertEqual(lines, [first[::-1], second[::-1]])

    def test_video_and_audio_tools(self):
        import subprocess
        import tempfile as temporary

        with temporary.TemporaryDirectory() as folder:
            path = os.path.join(folder, "clip.mp4")
            subprocess.run(
                [app.ffmpeg_path(), "-loglevel", "error", "-f", "lavfi", "-i", "testsrc=size=161x120:rate=10",
                 "-f", "lavfi", "-i", "sine=frequency=440", "-t", "2", "-c:v", "mpeg4", "-c:a", "aac", path],
                check=True,
            )
            with open(path, "rb") as handle:
                clip = handle.read()

        for extension in ("mp4", "webm", "mov", "mkv"):
            with self.subTest(video=extension):
                data, _, name, _ = app.convert_video(clip, "clip.mp4", extension)
                self.assertEqual(name, f"clip.{extension}")
                self.assertGreater(len(data), 1000)
        for extension in ("mp3", "m4a", "wav", "ogg", "flac"):
            with self.subTest(audio=extension):
                data, _, name, _ = app.convert_audio(clip, "clip.mp4", extension)
                self.assertEqual(name, f"clip.{extension}")
                self.assertGreater(len(data), 1000)
        self.assertTrue(app.video_to_gif(clip, "clip.mp4", length="1")[0].startswith(b"GIF8"))
        self.assertLess(len(app.trim_video(clip, "clip.mp4", "0", "0.5")[0]), len(app.convert_video(clip, "c.mp4")[0]))
        muted = app.mute_video(clip, "clip.mp4")[0]
        with self.assertRaisesRegex(RuntimeError, "no track"):
            app.convert_audio(muted, "muted.mp4")
        self.assertTrue(app.compress_video(clip, "clip.mp4", "strong")[0])
        wav = app.convert_audio(clip, "clip.mp4", "wav")[0]
        self.assertLess(len(app.trim_audio(wav, "a.wav", "0:00", "0:01")[0]), len(wav))
        with self.assertRaisesRegex(RuntimeError, "later than start"):
            app.trim_audio(wav, "a.wav", "5", "2")

    def test_ogg_works_for_low_quality_mono_recordings(self):
        sound = io.BytesIO()
        with wave.open(sound, "wb") as handle:
            handle.setnchannels(1)
            handle.setsampwidth(2)
            handle.setframerate(8000)
            handle.writeframes(bytes(16000))
        for bitrate in ("96", "128", "192", "256", "320"):
            with self.subTest(bitrate=bitrate):
                self.assertTrue(app.convert_audio(sound.getvalue(), "memo.wav", "ogg", bitrate)[0].startswith(b"OggS"))

    def test_media_upload_cannot_pull_in_other_files(self):
        playlist = b"#EXTM3U\n#EXT-X-TARGETDURATION:5\n#EXTINF:5,\nfile:///etc/passwd\n#EXT-X-ENDLIST\n"
        concat = b"ffconcat version 1.0\nfile '/etc/passwd'\n"
        for payload in (playlist, concat, b"not media at all"):
            with self.assertRaisesRegex(RuntimeError, "could not be read"):
                app.convert_audio(payload, "evil.mp3")

    def test_image_resize_compress_and_strip(self):
        from PIL import Image

        photo = Image.effect_noise((400, 200), 40).convert("RGB")
        exif = Image.Exif()
        exif[0x010F] = "SecretCamera"
        source = io.BytesIO()
        photo.save(source, "JPEG", quality=95, exif=exif)
        files = [("photo.jpg", source.getvalue())]

        resized, mime, name, _ = app.resize_images(files, "100", "")
        self.assertEqual((mime, name), ("image/jpeg", "photo_resized.jpg"))
        self.assertEqual(Image.open(io.BytesIO(resized)).size, (100, 50))
        compressed = app.compress_images(files, "strong")[0]
        self.assertLess(len(compressed), len(files[0][1]))
        clean = app.strip_image_metadata(files)[0]
        self.assertNotIn(b"SecretCamera", clean)
        self.assertEqual(dict(Image.open(io.BytesIO(clean)).getexif()), {})
        _, mime, name, _ = app.resize_images(files * 2, "", "20")
        self.assertEqual((mime, name), ("application/zip", "images_resized.zip"))
        with self.assertRaises(RuntimeError):
            app.resize_images(files, "", "")

    def test_avif_and_heic_pictures_convert(self):
        from PIL import Image

        for kind, extension in (("AVIF", "avif"), ("HEIF", "heic")):
            source = io.BytesIO()
            Image.new("RGB", (64, 48), "green").save(source, kind)
            data, mime, _ = app.convert_images([(f"a.{extension}", source.getvalue())], "png")
            self.assertEqual((mime, Image.open(io.BytesIO(data)).size), ("image/png", (64, 48)))

    def test_delete_and_reorder_pdf_pages(self):
        data = make_pdf(("First", "Second", "Third"))

        deleted, pages = app.delete_pdf_pages(data, "2")
        reader = PdfReader(io.BytesIO(deleted))
        self.assertEqual(pages, 2)
        self.assertIn("First", reader.pages[0].extract_text())
        self.assertIn("Third", reader.pages[1].extract_text())

        reordered, pages = app.reorder_pdf_pages(data, "3,1,2")
        reader = PdfReader(io.BytesIO(reordered))
        self.assertEqual(pages, 3)
        self.assertIn("Third", reader.pages[0].extract_text())
        self.assertIn("First", reader.pages[1].extract_text())
        self.assertIn("Second", reader.pages[2].extract_text())

        for spec in ("1,1,2", "1,2", "1,2,4", "one,two,three"):
            with self.subTest(spec=spec), self.assertRaises(RuntimeError):
                app.reorder_pdf_pages(data, spec)
        with self.assertRaises(RuntimeError):
            app.delete_pdf_pages(data, "1-3")

    def test_word_text_and_html_include_paragraphs_and_tables(self):
        data = make_docx()

        text = app.docx_to_text(data).decode()
        html = app.docx_to_html(data, "report.docx").decode()

        self.assertIn("Quarterly report", text)
        self.assertIn("Team\tCount", text)
        self.assertIn("Design\t4", text)
        self.assertIn("<h2>Quarterly report</h2>", html)
        self.assertIn("<table>", html)
        self.assertIn("Design", html)

    def test_excel_csv_and_json_export_all_visible_values(self):
        data, mime, rows = app.xlsx_to_csv(make_xlsx(), "book.xlsx")
        self.assertEqual((mime, rows), ("text/csv", 2))
        self.assertTrue(data.startswith(b"\xef\xbb\xbf"))
        self.assertEqual(list(csv.reader(io.StringIO(data.decode("utf-8-sig"))))[1], ["Design", "42"])

        workbook = Workbook()
        workbook.active.title = "One"
        workbook.active.append(["A"])
        workbook.active.append([1])
        second = workbook.create_sheet("Two")
        second.append(["B"])
        second.append([2])
        output = io.BytesIO()
        workbook.save(output)

        archive, mime, rows = app.xlsx_to_csv(output.getvalue(), "book.xlsx")
        self.assertEqual((mime, rows), ("application/zip", 4))
        with zipfile.ZipFile(io.BytesIO(archive)) as bundle:
            self.assertEqual(bundle.namelist(), ["book_One.csv", "book_Two.csv"])

        json_data, rows = app.xlsx_to_json(make_xlsx(), "book.xlsx")
        payload = json.loads(json_data)
        self.assertEqual(rows, 2)
        self.assertEqual(payload["sheet_count"], 1)
        self.assertEqual(payload["sheets"][0]["name"], "Summary")
        self.assertEqual(payload["sheets"][0]["rows"][1], ["Design", 42])

    def test_csv_to_excel_detects_delimiter_and_neutralizes_formulas(self):
        data, rows = app.csv_to_xlsx("Name;Value\n=1+1;7\nAlice;@command".encode())

        worksheet = load_workbook(io.BytesIO(data)).active
        self.assertEqual(rows, 2)
        self.assertEqual(worksheet["A1"].value, "Name")
        self.assertEqual(worksheet["A2"].value, "=1+1")
        self.assertEqual(worksheet["A2"].data_type, "s")
        self.assertEqual(worksheet["B3"].value, "@command")
        self.assertEqual(worksheet["B3"].data_type, "s")

    def test_json_to_csv_unions_keys_and_serializes_nested_values(self):
        source = json.dumps([
            {"name": "Ada", "meta": {"active": True}},
            {"name": "=command", "count": 2},
        ]).encode()

        data, rows = app.json_to_csv(source)
        values = list(csv.reader(io.StringIO(data.decode("utf-8-sig"))))

        self.assertEqual(rows, 2)
        self.assertEqual(values[0], ["name", "meta", "count"])
        self.assertEqual(values[1], ["Ada", '{"active":true}', ""])
        self.assertEqual(values[2], ["'=command", "", "2"])

    def test_image_conversion_supports_formats_and_archives(self):
        source = make_png("red")
        expected = {"png": "PNG", "jpeg": "JPEG", "webp": "WEBP", "bmp": "BMP", "tiff": "TIFF"}
        for image_format, pillow_format in expected.items():
            with self.subTest(image_format=image_format):
                data, mime, count = app.convert_images([("red.png", source)], image_format, 85)
                self.assertEqual(count, 1)
                with Image.open(io.BytesIO(data)) as image:
                    self.assertEqual(image.format, pillow_format)
                    self.assertEqual(image.size, (80, 60))

        archive, mime, count = app.convert_images(
            [("same.png", source), ("same.jpg", source)], "png", 85,
        )
        self.assertEqual((mime, count), ("application/zip", 2))
        with zipfile.ZipFile(io.BytesIO(archive)) as bundle:
            self.assertEqual(bundle.namelist(), ["same_1.png", "same_2.png"])

    def test_jpeg_conversion_flattens_alpha_to_white(self):
        output = io.BytesIO()
        Image.new("RGBA", (10, 10), (255, 0, 0, 0)).save(output, "PNG")

        data, _, _ = app.convert_images([("alpha.png", output.getvalue())], "jpeg", 90)
        with Image.open(io.BytesIO(data)) as image:
            self.assertEqual(image.mode, "RGB")
            self.assertEqual(image.getpixel((0, 0)), (255, 255, 255))


class TableAndExportTests(unittest.TestCase):
    def test_grid_from_boxes_rebuilds_rows_and_columns(self):
        boxes = [
            (0, 10, 0, 10, "Name"),
            (20, 30, 0, 10, "Count"),
            (0, 10, 20, 30, "Alice"),
            (20, 30, 20, 30, "7"),
        ]

        header, rows = app.grid_from_boxes(boxes)

        self.assertEqual(header, ["Name", "Count"])
        self.assertEqual(rows, [["Alice", "7"]])

    def test_finalize_merges_repeated_overflow_columns(self):
        result = app.finalize(
            ["Date", "Name", "Link", "Link"],
            [
                ["2026-11-27", "Alice", "https://example.test/a", ""],
                ["2026-11-28", "Bob", "https://example.test/b", ""],
            ],
            "test",
            [],
        )

        self.assertEqual(result["columns"], ["Date", "Name", "Link"])
        self.assertEqual(result["rows"][0], ["2026-11-27", "Alice", "https://example.test/a"])
        self.assertEqual(result["date_cols"], [0])

    def test_xlsx_export_preserves_dates_and_numbers(self):
        data = app.build_xlsx(
            ["Date", "Count", "Name"],
            [["2026-11-27", "7", "Alice"]],
            {0},
        )

        worksheet = load_workbook(io.BytesIO(data)).active

        self.assertEqual(worksheet["A2"].value, datetime(2026, 11, 27))
        self.assertEqual(worksheet["B2"].value, 7)
        self.assertEqual(worksheet["C2"].value, "Alice")
        self.assertEqual(worksheet.freeze_panes, "A2")
        self.assertEqual(worksheet.auto_filter.ref, "A1:C2")

    def test_xlsx_export_stores_numbers_as_numbers(self):
        def column(*values, other=()):
            rows = [[value, *other] for value in values]
            sheet = load_workbook(io.BytesIO(app.build_xlsx(["A", "B"][:1 + len(other)], rows, set()))).active
            return [(cell.value, cell.number_format) for cell in sheet["A"][1:]]

        self.assertEqual(column("1,250.50", "-45.00", "9"),
                         [(1250.5, "#,##0.00"), (-45, "0.00"), (9, "General")])
        self.assertEqual(column("1.250,50", "3,5"), [(1250.5, "#,##0.00"), (3.5, "0.0")])
        self.assertEqual(column("-4", "N/A"), [(-4, "General"), ("N/A", "General")])
        # codes, long IDs and phone numbers stay exactly as written
        for values in (("007", "100"), ("1234567890123456", "1"), ("+62812",)):
            self.assertEqual([value for value, _ in column(*values)], list(values))
        # "1,250" alone could mean 1250 or 1.25, so it is not guessed
        self.assertEqual([value for value, _ in column("1,250", "900")], ["1,250", "900"])
        # ...unless another column shows which style the table uses
        self.assertEqual(column("1,250", other=("2.50",))[0][0], 1250)
        self.assertEqual(column("1.250", other=("2,50",))[0][0], 1250)

    def test_spreadsheet_export_uses_formula_results(self):
        workbook = Workbook()
        workbook.active.append(["Qty", "Total", "Blank", "Unsaved"])
        workbook.active.append([2, "=A2*3", '=""', "=A2+1"])
        source = io.BytesIO()
        workbook.save(source)
        # openpyxl cannot calculate, so write the results Excel would have saved.
        patched = io.BytesIO()
        with zipfile.ZipFile(source) as before, zipfile.ZipFile(patched, "w") as after:
            for item in before.infolist():
                content = before.read(item)
                if item.filename == "xl/worksheets/sheet1.xml":
                    xml = content.decode()
                    for old, new in (('<c r="B2"><f>A2*3</f><v></v></c>', '<c r="B2"><f>A2*3</f><v>6</v></c>'),
                                     ('<c r="C2"><f>""</f><v></v></c>', '<c r="C2" t="str"><f>""</f><v></v></c>')):
                        self.assertIn(old, xml)
                        xml = xml.replace(old, new)
                    content = xml.encode()
                after.writestr(item, content)

        data, _, _ = app.xlsx_to_csv(patched.getvalue(), "book.xlsx")
        self.assertEqual(list(csv.reader(io.StringIO(data.decode("utf-8-sig"))))[1], ["2", "6", "", "'=A2+1"])
        payload = json.loads(app.xlsx_to_json(patched.getvalue(), "book.xlsx")[0])
        self.assertEqual(payload["sheets"][0]["rows"][1], [2, 6, "", "=A2+1"])

    def test_xlsx_export_keeps_formula_like_text_as_strings(self):
        data = app.build_xlsx(
            ["Name", "Value"],
            [["=1+1", "+2"], ["@command", "-3"]],
            set(),
        )

        worksheet = load_workbook(io.BytesIO(data)).active

        self.assertEqual(worksheet["A2"].value, "=1+1")
        self.assertEqual(worksheet["A2"].data_type, "s")
        self.assertEqual(worksheet["A3"].value, "@command")
        self.assertEqual(worksheet["A3"].data_type, "s")
        self.assertEqual(worksheet["B2"].value, "+2")
        self.assertEqual(worksheet["B2"].data_type, "s")

    def test_docx_export_contains_page_text(self):
        data = app.docx_from_pages([["Hello from page one"], ["Hello from page two"]])

        document = Document(io.BytesIO(data))
        text = "\n".join(paragraph.text for paragraph in document.paragraphs)

        self.assertIn("Hello from page one", text)
        self.assertIn("Hello from page two", text)


class HttpTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = app.AppServer(("127.0.0.1", 0), app.Handler)
        cls.base_url = f"http://127.0.0.1:{cls.server.server_port}"
        cls.pdf_data = make_pdf()
        cls.docx_data = make_docx()
        cls.xlsx_data = make_xlsx()
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join(timeout=5)

    def post_file(self, path, data, filename, headers=None):
        request = urllib.request.Request(
            self.base_url + path,
            data=data,
            headers={"X-Filename": urllib.parse.quote(filename), **(headers or {})},
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=20) as response:
            return response.status, response.headers, response.read()

    def post_multipart(self, path, files, headers=None):
        body, content_type = multipart_body(files)
        request = urllib.request.Request(
            self.base_url + path,
            data=body,
            headers={"Content-Type": content_type, **(headers or {})},
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=20) as response:
            return response.status, response.headers, response.read()

    def test_index_is_served(self):
        with urllib.request.urlopen(self.base_url + "/", timeout=5) as response:
            body = response.read().decode()

        self.assertEqual(response.status, 200)
        self.assertIn("Qilvestoir", body)
        self.assertNotIn("Any format in", body)
        self.assertIn("Local only - no upload", body)
        self.assertIn("Lay your document on the desk", body)
        self.assertNotIn("Same words. New clothes.", body)
        self.assertIn("Fair copies", body)
        self.assertIn("Transcribing…", body)
        self.assertIn("Done. Your copy is on the desk.", body)
        self.assertIn("The ink smudged. That format isn't supported yet.", body)
        self.assertIn("Lamp out.", body)
        self.assertNotIn("No fee for the scribe", body)
        self.assertNotIn("Then pick what to turn it into", body)
        self.assertIn('label:"Protect"', body)
        self.assertIn("PDF to PowerPoint", body)
        self.assertIn("Text to QR", body)
        self.assertIn("Reorder PDF Pages", body)
        self.assertIn('id="toolSearch"', body)
        self.assertIn('<meta name="color-scheme" content="light dark">', body)
        self.assertIn('id="themeToggle"', body)
        self.assertIn('id="quitButton"', body)
        self.assertIn('"api/quit"', body)
        self.assertIn('"api/events"', body)
        # Relative, so the page also works under a path such as /qilvestoir/.
        self.assertNotRegex(body, r"[\"'`]/api/")
        self.assertIn("new EventSource", body)
        self.assertIn("theme-changing", body)
        self.assertIn("--theme-duration", body)
        self.assertIn('html[data-theme="dark"]', body)
        self.assertIn("data:image/svg+xml;base64,", body)
        self.assertIn("Never leaves the room.", body)
        self.assertIn("#0e2b22", body)
        self.assertIn("#4fd6a0", body)
        self.assertIn("#f2f8f5", body)
        self.assertIn("brand-svg-light", body)
        self.assertIn("brand-svg-dark", body)
        self.assertIn("::-webkit-scrollbar-thumb", body)
        self.assertIn("scrollbar-color", body)
        self.assertNotIn("gradient", body)

    def test_page_and_errors_follow_the_configured_caps(self):
        with patch.object(app, "MAX_UPLOAD_BYTES", 123456789), patch.object(app, "MAX_MEDIA_BYTES", 987654321):
            with urllib.request.urlopen(self.base_url, timeout=5) as response:
                body = response.read().decode()
        self.assertIn("const MAX_UPLOAD=123456789,MAX_MEDIA=987654321;", body)
        self.assertNotIn("__MAX_", body)
        with patch.object(app, "MAX_UPLOAD_BYTES", 4):
            with self.assertRaises(urllib.error.HTTPError) as rejected:
                self._post("/api/convert", b"too large", {"X-Filename": "a.pdf"})
            self.assertEqual(rejected.exception.code, 413)
            payload = json.load(rejected.exception)
            rejected.exception.close()
            self.assertIn(app.gb_label(4), payload["error"])
        with patch.object(app, "MAX_MEDIA_BYTES", 4):
            with self.assertRaises(urllib.error.HTTPError) as rejected:
                self._post("/api/video-mute", b"too large", {"X-Filename": "a.mp4"})
            self.assertEqual(rejected.exception.code, 413)
            payload = json.load(rejected.exception)
            rejected.exception.close()
            self.assertIn(app.gb_label(4), payload["error"])

    def test_status_reports_local_models(self):
        with patch.object(app, "ollama_models", return_value=["qwen2.5:3b"]):
            with urllib.request.urlopen(self.base_url + "/api/status", timeout=5) as response:
                payload = json.load(response)

        self.assertEqual(payload, {"ollama": ["qwen2.5:3b"]})

    def test_shared_server_cannot_be_stopped_from_the_browser(self):
        with patch.object(app, "KEEP_ALIVE", True):
            with urllib.request.urlopen(self.base_url + "/", timeout=5) as response:
                self.assertIn('id="quitButton" hidden', response.read().decode())
            request = urllib.request.Request(
                self.base_url + "/api/quit", data=b"", method="POST", headers={"X-Qilvestoir-Quit": "1"})
            with self.assertRaises(urllib.error.HTTPError) as rejected:
                urllib.request.urlopen(request, timeout=5)
        self.assertEqual(rejected.exception.code, 403)
        with patch.object(app, "KEEP_ALIVE", False):
            with urllib.request.urlopen(self.base_url + "/", timeout=5) as response:
                self.assertNotIn('id="quitButton" hidden', response.read().decode())

    def _wait_for_job(self, job_id):
        for _ in range(300):
            with urllib.request.urlopen(f"{self.base_url}/api/jobs/{job_id}", timeout=5) as response:
                status = json.load(response)
            if status["state"] in ("done", "error"):
                return status
            time.sleep(0.1)
        self.fail("the job did not finish")

    def _post(self, path, body=b"", headers=None):
        request = urllib.request.Request(self.base_url + path, data=body, method="POST", headers=headers or {})
        with urllib.request.urlopen(request, timeout=30) as response:
            return response.status, json.load(response)

    def test_media_job_runs_in_the_background_and_can_be_released(self):
        wav = io.BytesIO()
        with wave.open(wav, "wb") as sound:
            sound.setnchannels(1)
            sound.setsampwidth(2)
            sound.setframerate(8000)
            sound.writeframes(bytes(range(256)) * 250)
        code, started = self._post("/api/audio-convert", wav.getvalue(), {"X-Filename": "tone.wav", "X-Format": "mp3"})
        self.assertEqual(code, 202)
        job_id = started["job"]
        status = self._wait_for_job(job_id)
        self.assertEqual((status["state"], status["filename"]), ("done", "tone.mp3"), status)
        folder = app.JOBS[job_id]["folder"]
        self.assertFalse((folder / "input").exists())  # the upload is not kept
        with urllib.request.urlopen(f"{self.base_url}/api/jobs/{job_id}/result", timeout=5) as response:
            self.assertEqual(len(response.read()), status["size"])
            self.assertIn("tone.mp3", response.headers["Content-Disposition"])

        self._post(f"/api/jobs/{job_id}/cancel")
        self.assertFalse(folder.exists())
        with self.assertRaises(urllib.error.HTTPError) as gone:
            urllib.request.urlopen(f"{self.base_url}/api/jobs/{job_id}", timeout=5)
        self.assertEqual(gone.exception.code, 404)

    def test_media_job_reports_bad_files_and_enforces_the_limit(self):
        _, started = self._post("/api/video-mute", b"not a video", {"X-Filename": "a.mp4"})
        status = self._wait_for_job(started["job"])
        self.assertEqual(status["state"], "error")
        self.assertIn("could not be read", status["error"])
        app.remove_job(started["job"])
        with patch.object(app, "MAX_MEDIA_BYTES", 4):
            with self.assertRaises(urllib.error.HTTPError) as rejected:
                self._post("/api/video-mute", b"too large", {"X-Filename": "a.mp4"})
        self.assertEqual(rejected.exception.code, 413)

    def test_form_uploads_keep_binary_content_and_names(self):
        awkward = b"\r\n--\r\n\r\n\x00\xff\r\n--almost" * 3
        body = (b'--XyZ\r\nContent-Disposition: form-data; name="files"; filename="r\xc3\xa9sum\xc3\xa9.bin"\r\n\r\n'
                + awkward + b'\r\n--XyZ\r\nContent-Disposition: form-data; name="files"; filename="empty.txt"\r\n'
                b"Content-Type: text/plain\r\n\r\n\r\n--XyZ--\r\n")
        files = app.multipart_files(body, "multipart/form-data; boundary=XyZ")
        self.assertEqual([data for _, data in files], [awkward, b""])
        self.assertTrue(files[0][0].endswith(".bin"))
        with self.assertRaisesRegex(RuntimeError, "could not be read"):
            app.multipart_files(body[:-20], "multipart/form-data; boundary=XyZ")

    def test_a_large_upload_waits_its_turn_then_goes_through(self):
        original = app.LARGE_UPLOAD_BYTES
        self.addCleanup(setattr, app, "LARGE_UPLOAD_BYTES", original)
        app.LARGE_UPLOAD_BYTES = 10
        ahead = [app.LARGE_UPLOADS.join(1) for _ in range(app.LARGE_UPLOADS_AT_ONCE)]
        answers = []

        def send():
            try:
                self._post("/api/merge-pdf", b"x" * 100, {})
            except urllib.error.HTTPError as error:
                answers.append(error.code)

        sender = threading.Thread(target=send)
        sender.start()
        try:
            sender.join(0.5)
            self.assertEqual(answers, [])  # still in line
        finally:
            for ticket in ahead:
                app.LARGE_UPLOADS.leave(ticket)
        sender.join(5)
        self.assertEqual(answers, [400])  # handled: this body is not a real upload

    def test_the_line_lets_two_in_and_tells_the_rest_where_they_stand(self):
        line, order, done = app.WaitingLine(2), [], threading.Event()
        first, second = line.join(1, "one"), line.join(1, "two")
        self.assertIsNone(line.join(0.05, "gave up"))

        def wait(name):
            ticket = line.join(5, name)
            order.append(name)
            done.wait(5)
            line.leave(ticket)

        waiting = []
        for name in "abc":
            waiting.append(threading.Thread(target=wait, args=(name,)))
            waiting[-1].start()
            while line.position(name) is None:
                time.sleep(0.01)
        self.assertEqual([line.position(name) for name in ("one", "two", "a", "b", "c")], [0, 0, 1, 2, 3])
        self.assertIsNone(line.position("gave up"))
        line.leave(first)
        while not order:
            time.sleep(0.01)
        self.assertEqual([line.position(name) for name in "abc"], [0, 1, 2])
        done.set()
        line.leave(second)
        for thread in waiting:
            thread.join(5)
        self.assertEqual(sorted(order), ["a", "b", "c"])
        self.assertEqual(order[0], "a")

    def test_a_huge_upload_runs_alone_and_keeps_its_turn(self):
        line, order = app.WaitingLine(2), []
        small = line.join(1, "small")
        self.assertIsNone(line.join(0.05, "huge", takes=2))

        def wait(name, takes):
            ticket = line.join(5, name, takes)
            order.append(name)
            time.sleep(0.05)
            line.leave(ticket)

        huge = threading.Thread(target=wait, args=("huge", 2))
        huge.start()
        while line.position("huge") is None:
            time.sleep(0.01)
        later = threading.Thread(target=wait, args=("later", 1))
        later.start()
        while line.position("later") is None:
            time.sleep(0.01)
        # there is a free place, but nobody overtakes the huge one
        self.assertEqual((line.position("small"), line.position("huge"), line.position("later")), (0, 1, 2))
        line.leave(small)
        huge.join(5)
        later.join(5)
        self.assertEqual(order, ["huge", "later"])

    def test_the_page_can_ask_for_its_place_in_line(self):
        ticket = app.LARGE_UPLOADS.join(1, "abc")
        self.addCleanup(app.LARGE_UPLOADS.leave, ticket)
        with urllib.request.urlopen(self.base_url + "/api/line/abc", timeout=5) as response:
            self.assertEqual(response.read(), b'{"position": 0}')

    @unittest.skipUnless(app.ISOLATE_CONVERSIONS, "separate processes are used on Linux only")
    def test_big_uploads_are_converted_apart_and_a_killed_one_leaves_the_server_up(self):
        for name in ("ISOLATE_BYTES", "CONVERSION_WORKER"):
            self.addCleanup(setattr, app, name, getattr(app, name))
        app.ISOLATE_BYTES = 10
        request = urllib.request.Request(self.base_url + "/api/text-to-pdf", data=b"hello from a worker",
                                         method="POST", headers={"X-Filename": "a.txt"})
        with urllib.request.urlopen(request, timeout=30) as response:
            self.assertTrue(response.read().startswith(b"%PDF"))

        app.CONVERSION_WORKER = die_like_out_of_memory
        with self.assertRaises(urllib.error.HTTPError) as failed:
            self._post("/api/text-to-pdf", b"hello from a worker", {"X-Filename": "a.txt"})
        self.assertEqual(failed.exception.code, 507)
        with urllib.request.urlopen(self.base_url + "/", timeout=5) as response:
            self.assertEqual(response.status, 200)

    def test_results_are_kept_two_days_across_restarts_then_deleted(self):
        _, started = self._post("/api/video-mute", b"junk", {"X-Filename": "a.mp4"})
        self._wait_for_job(started["job"])  # a failure is not worth keeping
        app.remove_job(started["job"])

        job_id, source = app.create_job(4)
        job = app.JOBS[job_id]
        out = job["folder"] / "output.mp3"
        out.write_bytes(b"data")
        source.write_bytes(b"orig")
        app.run_job(job_id, lambda *_: (out, "audio/mpeg", "song.mp3", "done"), "a.wav", {})
        self.assertFalse(source.exists())
        finished = job["finished"]
        half_done, _ = app.create_job(4)
        half_folder = app.JOBS[half_done]["folder"]

        app.JOBS.clear()  # a restart forgets everything held in memory
        app.load_jobs()
        self.assertFalse(half_folder.exists())
        status = app.job_status(job_id)
        self.assertEqual((status["state"], status["filename"]), ("done", "song.mp3"))
        self.assertTrue(172000 < status["expires_in"] <= 172800)

        app.clean_jobs(now=finished + 47 * 3600)
        self.assertTrue(out.exists())
        app.cancel_active_jobs()  # stopping the app leaves results alone
        self.assertTrue(out.exists())
        app.clean_jobs(now=finished + 48 * 3600 + 1)
        self.assertFalse(out.parent.exists())
        self.assertNotIn(job_id, app.JOBS)

    def test_storage_ceiling_refuses_new_uploads(self):
        with patch.object(app, "MAX_STORED_BYTES", 10):
            with self.assertRaisesRegex(app.RequestError, "storage is full"):
                app.create_job(6)

    def test_disk_space_counts_jobs_still_in_flight(self):
        from collections import namedtuple

        self.assertEqual(app.MAX_MEDIA_BYTES, 10 * 1024 ** 3)
        usage = namedtuple("usage", "total used free")(0, 0, 30 * 1024 ** 3)
        with patch.object(app.shutil, "disk_usage", return_value=usage):
            first, _ = app.create_job(10 * 1024 ** 3)  # needs 20 GB of the 30
            try:
                with self.assertRaisesRegex(app.RequestError, "disk space"):
                    app.create_job(10 * 1024 ** 3)
            finally:
                app.remove_job(first)

    def test_waiting_jobs_can_be_cancelled_and_expire(self):
        app.MEDIA_SLOTS.acquire()
        app.MEDIA_SLOTS.acquire()
        try:
            _, started = self._post("/api/video-mute", b"x" * 100, {"X-Filename": "a.mp4"})
            job = app.JOBS[started["job"]]
            app.clean_jobs(now=job["seen"] + app.JOB_ABANDONED_SECONDS + 1)  # nobody is asking about it
            for _ in range(50):
                if started["job"] not in app.JOBS:
                    break
                time.sleep(0.1)
            self.assertNotIn(started["job"], app.JOBS)
            self.assertFalse(job["folder"].exists())
        finally:
            app.MEDIA_SLOTS.release()
            app.MEDIA_SLOTS.release()

        _, started = self._post("/api/video-mute", b"junk", {"X-Filename": "a.mp4"})
        self._wait_for_job(started["job"])
        app.clean_jobs(now=app.JOBS[started["job"]]["finished"] + app.JOB_ERROR_SECONDS + 1)
        self.assertNotIn(started["job"], app.JOBS)

    def test_quit_endpoint_requires_header_and_stops_server(self):
        server = app.AppServer(("127.0.0.1", 0), app.Handler)
        base_url = f"http://127.0.0.1:{server.server_port}"
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            request = urllib.request.Request(base_url + "/api/quit", data=b"", method="POST")
            with self.assertRaises(urllib.error.HTTPError) as rejected:
                urllib.request.urlopen(request, timeout=5)
            self.assertEqual(rejected.exception.code, 403)
            rejected.exception.close()
            self.assertTrue(thread.is_alive())

            request = urllib.request.Request(
                base_url + "/api/quit",
                data=b"",
                headers={"X-Qilvestoir-Quit": "1"},
                method="POST",
            )
            with urllib.request.urlopen(request, timeout=5) as response:
                payload = json.load(response)
            self.assertEqual(payload, {"stopping": True})
            thread.join(timeout=5)
            self.assertFalse(thread.is_alive())
        finally:
            if thread.is_alive():
                server.shutdown()
            server.server_close()
            thread.join(timeout=5)

    def test_last_event_stream_close_stops_server(self):
        with patch.object(app, "TAB_CLOSE_GRACE_SECONDS", 0.05):
            server = app.AppServer(("127.0.0.1", 0), app.Handler)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            connections = []
            responses = []
            try:
                for _ in range(2):
                    connection = http.client.HTTPConnection("127.0.0.1", server.server_port, timeout=5)
                    connection.request("GET", "/api/events")
                    response = connection.getresponse()
                    self.assertEqual(response.status, 200)
                    self.assertIn("text/event-stream", response.getheader("Content-Type"))
                    connections.append(connection)
                    responses.append(response)
                self.assertEqual(server.viewers, 2)

                responses[0].close()
                deadline = time.monotonic() + 3
                while server.viewers != 1 and time.monotonic() < deadline:
                    time.sleep(0.01)
                self.assertEqual(server.viewers, 1)
                time.sleep(0.1)
                self.assertTrue(thread.is_alive())

                responses[1].close()
                thread.join(timeout=3)
                self.assertFalse(thread.is_alive())
            finally:
                for response in responses:
                    response.close()
                for connection in connections:
                    connection.close()
                if thread.is_alive():
                    server.shutdown()
                server.server_close()
                thread.join(timeout=5)

    def test_refresh_cancels_pending_tab_close_shutdown(self):
        with patch.object(app, "TAB_CLOSE_GRACE_SECONDS", 0.2):
            server = app.AppServer(("127.0.0.1", 0), app.Handler)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            try:
                server.viewer_connected()
                server.viewer_disconnected()
                server.viewer_connected()
                time.sleep(0.3)
                self.assertTrue(thread.is_alive())
                server.viewer_disconnected()
                thread.join(timeout=3)
                self.assertFalse(thread.is_alive())
            finally:
                if thread.is_alive():
                    server.shutdown()
                server.server_close()
                thread.join(timeout=5)

    def test_xlsx_endpoint_returns_workbook(self):
        request = urllib.request.Request(
            self.base_url + "/api/xlsx",
            data=json.dumps({
                "columns": ["Name", "Count"],
                "rows": [["Alice", "7"]],
                "date_cols": [],
            }).encode(),
            headers={"Content-Type": "application/json"},
            method="POST",
        )

        with urllib.request.urlopen(request, timeout=5) as response:
            data = response.read()
            content_type = response.headers["Content-Type"]

        worksheet = load_workbook(io.BytesIO(data)).active
        self.assertIn("spreadsheetml.sheet", content_type)
        self.assertEqual(worksheet["A2"].value, "Alice")
        self.assertEqual(worksheet["B2"].value, 7)

    def test_new_pdf_output_endpoints_return_downloadable_files(self):
        cases = [
            ("/api/pptx", "presentationml.presentation", "sample.pptx"),
            ("/api/png", "image/png", "sample.png"),
            ("/api/text", "text/plain", "sample.txt"),
            ("/api/html", "text/html", "sample.html"),
            ("/api/markdown", "text/markdown", "sample.md"),
        ]
        single_page_pdf = make_pdf(("One page",))
        for path, content_type, filename in cases:
            with self.subTest(path=path):
                status, headers, body = self.post_file(path, single_page_pdf, "sample.pdf")
                self.assertEqual(status, 200)
                self.assertIn(content_type, headers["Content-Type"])
                self.assertEqual(urllib.parse.unquote(headers["X-Filename"]), filename)
                self.assertTrue(body)

    def test_any_to_pdf_combines_mixed_files_in_order(self):
        files = [("photo.png", make_png("red")), ("report.pdf", self.pdf_data), ("letter.docx", self.docx_data),
                 ("book.xlsx", self.xlsx_data), ("rows.csv", b"a,b\n1,2\n"), ("notes.txt", b"hello"),
                 ("readme.md", b"# Title"), ("page.html", b"<p>web</p>"), ("data.json", b'[{"a": 1}]')]
        status, headers, body = self.post_multipart("/api/any-to-pdf", files)

        self.assertEqual(status, 200)
        self.assertEqual(urllib.parse.unquote(headers["X-Filename"]), "combined.pdf")
        pages = PdfReader(io.BytesIO(body)).pages
        self.assertGreaterEqual(len(pages), len(files))
        self.assertIn("Alpha", pages[1].extract_text())

    def test_any_to_jpg_and_png_make_one_picture_per_page(self):
        status, headers, body = self.post_multipart("/api/any-to-jpg", [("notes.txt", b"hello")])
        self.assertEqual((status, headers["Content-Type"]), (200, "image/jpeg"))
        self.assertEqual(Image.open(io.BytesIO(body)).format, "JPEG")

        status, headers, body = self.post_multipart(
            "/api/any-to-png", [("same.docx", self.docx_data), ("same.png", make_png("blue"))])
        self.assertEqual((status, headers["Content-Type"]), (200, "application/zip"))
        with zipfile.ZipFile(io.BytesIO(body)) as archive:
            names = archive.namelist()
            self.assertEqual(len(set(names)), len(names))
            self.assertGreaterEqual(len(names), 2)
            for name in names:
                self.assertEqual(Image.open(io.BytesIO(archive.read(name))).format, "PNG")

    def test_any_to_pdf_refuses_unknown_files(self):
        with self.assertRaises(urllib.error.HTTPError) as caught:
            self.post_multipart("/api/any-to-pdf", [("program.exe", b"MZ")])
        self.assertIn("program.exe", json.loads(caught.exception.read())["error"])

    def test_image_and_merge_multipart_endpoints(self):
        status, headers, body = self.post_multipart(
            "/api/images-to-pdf",
            [("red.png", make_png("red")), ("blue.png", make_png("blue"))],
        )
        self.assertEqual(status, 200)
        self.assertEqual(headers["X-Filename"], "images.pdf")
        self.assertEqual(len(PdfReader(io.BytesIO(body)).pages), 2)

        status, headers, body = self.post_multipart(
            "/api/merge-pdf",
            [("first.pdf", self.pdf_data), ("second.pdf", self.pdf_data)],
        )
        self.assertEqual(status, 200)
        self.assertEqual(headers["X-Filename"], "merged.pdf")
        self.assertEqual(len(PdfReader(io.BytesIO(body)).pages), 4)

    def test_office_to_pdf_and_page_tool_endpoints(self):
        status, headers, body = self.post_file("/api/docx-to-pdf", self.docx_data, "report.docx")
        self.assertEqual(status, 200)
        self.assertTrue(body.startswith(b"%PDF"))

        status, headers, body = self.post_file("/api/xlsx-to-pdf", self.xlsx_data, "book.xlsx")
        self.assertEqual(status, 200)
        self.assertTrue(body.startswith(b"%PDF"))

        status, headers, body = self.post_file(
            "/api/extract-pdf", self.pdf_data, "sample.pdf", {"X-Pages": "2"},
        )
        self.assertEqual(status, 200)
        self.assertEqual(headers["X-Pages"], "1")
        self.assertEqual(len(PdfReader(io.BytesIO(body)).pages), 1)

        status, headers, body = self.post_file(
            "/api/rotate-pdf", self.pdf_data, "sample.pdf", {"X-Rotation": "180"},
        )
        self.assertEqual(status, 200)
        self.assertEqual(PdfReader(io.BytesIO(body)).pages[0].rotation, 180)

    def test_expanded_pdf_endpoints_return_downloadable_files(self):
        cases = [
            ("/api/tiff", "image/tiff", "sample.tiff", {"X-Dpi": "72"}),
            ("/api/bmp", "application/zip", "sample_bmp.zip", {"X-Dpi": "72"}),
            ("/api/pdf-to-json", "application/json", "sample.json", {}),
            ("/api/split-pdf", "application/zip", "sample_split.zip", {}),
            ("/api/compress-pdf", "application/pdf", "sample_compressed.pdf", {}),
            ("/api/watermark-pdf", "application/pdf", "sample_watermarked.pdf", {"X-Watermark": "TEST"}),
            ("/api/page-numbers-pdf", "application/pdf", "sample_numbered.pdf", {"X-Start": "3"}),
            ("/api/delete-pdf-pages", "application/pdf", "sample_pages-removed.pdf", {"X-Pages": "1"}),
            ("/api/reorder-pdf", "application/pdf", "sample_reordered.pdf", {"X-Pages": "2,1"}),
        ]
        for path, content_type, filename, headers in cases:
            with self.subTest(path=path):
                status, response_headers, body = self.post_file(path, self.pdf_data, "sample.pdf", headers)
                self.assertEqual(status, 200)
                self.assertIn(content_type, response_headers["Content-Type"])
                self.assertEqual(urllib.parse.unquote(response_headers["X-Filename"]), filename)
                self.assertTrue(body)

    def test_create_pdf_endpoints_accept_text_markup_and_html(self):
        cases = [
            ("/api/text-to-pdf", "Hello from text".encode(), "notes.txt", "notes.pdf"),
            ("/api/markdown-to-pdf", b"# Heading\n\nBody", "notes.md", "notes.pdf"),
            ("/api/html-to-pdf", b"<h1>Heading</h1><p>Body</p>", "notes.html", "notes.pdf"),
        ]
        for path, data, filename, expected in cases:
            with self.subTest(path=path):
                status, headers, body = self.post_file(path, data, filename)
                self.assertEqual(status, 200)
                self.assertTrue(body.startswith(b"%PDF"))
                self.assertEqual(urllib.parse.unquote(headers["X-Filename"]), expected)

    def test_document_spreadsheet_and_data_endpoints(self):
        status, headers, body = self.post_file("/api/docx-to-text", self.docx_data, "report.docx")
        self.assertIn(b"Quarterly report", body)
        self.assertEqual(urllib.parse.unquote(headers["X-Filename"]), "report.txt")

        status, headers, body = self.post_file("/api/docx-to-html", self.docx_data, "report.docx")
        self.assertIn(b"<table>", body)
        self.assertEqual(urllib.parse.unquote(headers["X-Filename"]), "report.html")

        status, headers, body = self.post_file("/api/xlsx-to-csv", self.xlsx_data, "book.xlsx")
        self.assertIn(b"Design,42", body)
        self.assertEqual(headers["X-Rows"], "2")

        status, headers, body = self.post_file("/api/xlsx-to-json", self.xlsx_data, "book.xlsx")
        self.assertEqual(json.loads(body)["sheets"][0]["rows"][1], ["Design", 42])

        status, headers, body = self.post_file(
            "/api/csv-to-xlsx", b"Name,Count\nAlice,7\n", "data.csv",
        )
        worksheet = load_workbook(io.BytesIO(body)).active
        self.assertEqual(worksheet["A2"].value, "Alice")
        self.assertEqual(worksheet["B2"].value, 7)

        status, headers, body = self.post_file(
            "/api/json-to-csv", b'[{"name":"Ada","count":2}]', "data.json",
        )
        self.assertIn(b"name,count", body)
        self.assertIn(b"Ada,2", body)

    def test_image_conversion_endpoint_returns_zip_for_multiple_files(self):
        status, headers, body = self.post_multipart(
            "/api/image-convert",
            [("red.png", make_png("red")), ("blue.png", make_png("blue"))],
            {"X-Image-Format": "jpeg", "X-Quality": "80"},
        )
        self.assertEqual(status, 200)
        self.assertEqual(headers["Content-Type"], "application/zip")
        self.assertEqual(urllib.parse.unquote(headers["X-Filename"]), "red_jpg.zip")
        with zipfile.ZipFile(io.BytesIO(body)) as bundle:
            self.assertEqual(bundle.namelist(), ["red.jpg", "blue.jpg"])
            with Image.open(io.BytesIO(bundle.read("red.jpg"))) as image:
                self.assertEqual(image.format, "JPEG")

    def test_invalid_reorder_returns_json_error(self):
        request = urllib.request.Request(
            self.base_url + "/api/reorder-pdf",
            data=self.pdf_data,
            headers={"X-Filename": "sample.pdf", "X-Pages": "1,1"},
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as raised:
            urllib.request.urlopen(request, timeout=5)

        self.assertEqual(raised.exception.code, 400)
        self.assertIn("exactly once", json.load(raised.exception)["error"])
        raised.exception.close()

    def test_invalid_page_range_returns_json_error(self):
        request = urllib.request.Request(
            self.base_url + "/api/extract-pdf",
            data=self.pdf_data,
            headers={"X-Filename": "sample.pdf", "X-Pages": "not-a-page"},
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as raised:
            urllib.request.urlopen(request, timeout=5)

        self.assertEqual(raised.exception.code, 400)
        self.assertIn("page ranges", json.load(raised.exception)["error"])
        raised.exception.close()

    def test_invalid_upload_returns_json_error(self):
        request = urllib.request.Request(
            self.base_url + "/api/convert",
            data=b"not a pdf",
            headers={"X-Filename": "broken.pdf"},
            method="POST",
        )

        with self.assertRaises(urllib.error.HTTPError) as raised:
            urllib.request.urlopen(request, timeout=5)

        self.assertEqual(raised.exception.code, 400)
        payload = json.load(raised.exception)
        raised.exception.close()
        self.assertIn("error", payload)


class UploadCapTests(unittest.TestCase):
    def test_caps_are_read_from_the_environment_in_gb(self):
        with patch.dict(os.environ, {"QILVESTOIR_MAX_UPLOAD_GB": "2.5", "QILVESTOIR_MAX_MEDIA_GB": "20"}):
            self.assertEqual(app.env_gb("QILVESTOIR_MAX_UPLOAD_GB", 5), int(2.5 * 1024 ** 3))
            self.assertEqual(app.env_gb("QILVESTOIR_MAX_MEDIA_GB", 10), 20 * 1024 ** 3)
        with patch.dict(os.environ, {"QILVESTOIR_MAX_UPLOAD_GB": "  "}):
            self.assertEqual(app.env_gb("QILVESTOIR_MAX_UPLOAD_GB", 5), 5 * 1024 ** 3)
        for bad in ("lots", "0", "-3", "nan", "inf"):
            with patch.dict(os.environ, {"QILVESTOIR_MAX_UPLOAD_GB": bad}):
                with self.assertRaises(SystemExit):
                    app.env_gb("QILVESTOIR_MAX_UPLOAD_GB", 5)

    def test_gb_label_reads_plainly(self):
        self.assertEqual(app.gb_label(5 * 1024 ** 3), "5 GB")
        self.assertEqual(app.gb_label(int(0.5 * 1024 ** 3)), "0.5 GB")
        self.assertEqual(app.gb_label(int(12.5 * 1024 ** 3)), "12.5 GB")


class SplashTests(unittest.TestCase):
    def test_close_splash_is_a_no_op_without_a_splash_build(self):
        app.close_splash()

    def test_close_splash_closes_the_packaged_splash(self):
        closed = []
        fake = types.ModuleType("pyi_splash")
        fake.close = lambda: closed.append(True)
        with patch.dict(sys.modules, {"pyi_splash": fake}):
            app.close_splash()
        self.assertEqual(closed, [True])

    def test_close_splash_survives_a_splash_that_is_already_gone(self):
        fake = types.ModuleType("pyi_splash")

        def broken_close():
            raise RuntimeError("splash already closed")

        fake.close = broken_close
        with patch.dict(sys.modules, {"pyi_splash": fake}):
            app.close_splash()


if __name__ == "__main__":
    unittest.main()
