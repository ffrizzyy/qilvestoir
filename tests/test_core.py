import io
import json
import threading
import unittest
import urllib.error
import urllib.request
from datetime import datetime
from unittest.mock import patch

from docx import Document
from openpyxl import load_workbook

import pdf_converter_app as app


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

    def test_docx_export_contains_page_text(self):
        data = app.docx_from_pages([["Hello from page one"], ["Hello from page two"]])

        document = Document(io.BytesIO(data))
        text = "\n".join(paragraph.text for paragraph in document.paragraphs)

        self.assertIn("Hello from page one", text)
        self.assertIn("Hello from page two", text)


class HttpTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        cls.base_url = f"http://127.0.0.1:{cls.server.server_port}"
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join(timeout=5)

    def test_index_is_served(self):
        with urllib.request.urlopen(self.base_url + "/", timeout=5) as response:
            body = response.read().decode()

        self.assertEqual(response.status, 200)
        self.assertIn("PDF Converter", body)
        self.assertIn("Your files never leave this computer", body)

    def test_status_reports_local_models(self):
        with patch.object(app, "ollama_models", return_value=["qwen2.5:3b"]):
            with urllib.request.urlopen(self.base_url + "/api/status", timeout=5) as response:
                payload = json.load(response)

        self.assertEqual(payload, {"ollama": ["qwen2.5:3b"]})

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
