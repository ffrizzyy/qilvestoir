import csv
import http.client
import io
import json
import threading
import time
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

        self.assertTrue(set("مرحبا").issubset(set(text)))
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

    def post_multipart(self, path, files):
        body, content_type = multipart_body(files)
        request = urllib.request.Request(
            self.base_url + path,
            data=body,
            headers={"Content-Type": content_type},
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=20) as response:
            return response.status, response.headers, response.read()

    def test_index_is_served(self):
        with urllib.request.urlopen(self.base_url + "/", timeout=5) as response:
            body = response.read().decode()

        self.assertEqual(response.status, 200)
        self.assertIn("Qilvestoir", body)
        self.assertIn("Same words. New clothes.", body)
        self.assertIn("Private", body)
        self.assertNotIn("no upload", body)
        self.assertIn("Convert from PDF", body)
        self.assertIn("PDF to PowerPoint", body)
        self.assertIn('<meta name="color-scheme" content="light dark">', body)
        self.assertIn('id="themeToggle"', body)
        self.assertIn('id="quitButton"', body)
        self.assertIn("/api/quit", body)
        self.assertIn("/api/events", body)
        self.assertIn("new EventSource", body)
        self.assertIn("theme-changing", body)
        self.assertIn("--theme-duration", body)
        self.assertIn('html[data-theme="dark"]', body)
        self.assertIn("data:image/svg+xml;base64,", body)
        self.assertIn("#f4ede0", body)
        self.assertIn("#8c2f39", body)

    def test_status_reports_local_models(self):
        with patch.object(app, "ollama_models", return_value=["qwen2.5:3b"]):
            with urllib.request.urlopen(self.base_url + "/api/status", timeout=5) as response:
                payload = json.load(response)

        self.assertEqual(payload, {"ollama": ["qwen2.5:3b"]})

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


if __name__ == "__main__":
    unittest.main()
