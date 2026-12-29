import io
import json
import subprocess
import tempfile
import threading
import unittest
import urllib.request
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pypdf import PdfReader
from reportlab.pdfgen import canvas

import pdf_converter_app as app


def pdf(text="Alpha", pages=2):
    output = io.BytesIO()
    sheet = canvas.Canvas(output, pagesize=(300, 400))
    for _ in range(pages):
        sheet.drawString(60, 200, text)
        sheet.showPage()
    sheet.save()
    return output.getvalue()


def picture(color="red", size=(80, 40), kind="PNG"):
    output = io.BytesIO()
    Image.new("RGB", size, color).save(output, kind)
    return output.getvalue()


def epub(body="<h1>Chapter</h1><p>Once upon a time</p>"):
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w") as book:
        book.writestr("mimetype", "application/epub+zip")
        book.writestr("META-INF/container.xml",
                      '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                      '<rootfile full-path="OEBPS/content.opf"/></rootfiles></container>')
        book.writestr("OEBPS/content.opf",
                      '<package xmlns="http://www.idpf.org/2007/opf"><manifest><item id="a" href="a.xhtml"/></manifest>'
                      '<spine><itemref idref="a"/></spine></package>')
        book.writestr("OEBPS/a.xhtml", f"<html><body>{body}</body></html>")
    return output.getvalue()


class PdfToolTests(unittest.TestCase):
    def test_password_can_be_added_and_removed(self):
        locked = app.lock_pdf([("a.pdf", pdf())], "s3cret é")[0]
        self.assertTrue(PdfReader(io.BytesIO(locked)).is_encrypted)
        with self.assertRaisesRegex(RuntimeError, "not correct"):
            app.unlock_pdf([("a.pdf", locked)], "wrong")
        unlocked = PdfReader(io.BytesIO(app.unlock_pdf([("a.pdf", locked)], "s3cret é")[0]))
        self.assertFalse(unlocked.is_encrypted)
        self.assertIn("Alpha", unlocked.pages[0].extract_text())
        with self.assertRaisesRegex(RuntimeError, "no password"):
            app.unlock_pdf([("a.pdf", pdf())], "x")
        with self.assertRaisesRegex(RuntimeError, "Enter a password"):
            app.lock_pdf([("a.pdf", pdf())], "")

    def test_crop_and_embedded_pictures(self):
        cropped = PdfReader(io.BytesIO(app.crop_pdf([("a.pdf", pdf())], "10", "", "10", "25")[0]))
        self.assertEqual([round(float(v)) for v in cropped.pages[0].cropbox], [30, 100, 270, 400])
        with self.assertRaisesRegex(RuntimeError, "whole page"):
            app.crop_pdf([("a.pdf", pdf())], "50", "", "50", "")

        with_picture = app.images_to_pdf([("a.png", picture("blue"))])[0]
        found = app.pdf_pictures([("a.pdf", with_picture)])[0]
        self.assertEqual(len(zipfile.ZipFile(io.BytesIO(found)).namelist()), 1)
        with self.assertRaisesRegex(RuntimeError, "No pictures"):
            app.pdf_pictures([("a.pdf", pdf())])


class PictureToolTests(unittest.TestCase):
    def test_gif_join_crop_rotate_and_icon(self):
        pair = [("a.png", picture("red")), ("b.png", picture("blue", (40, 40)))]
        gif = Image.open(io.BytesIO(app.pictures_to_gif(pair)[0]))
        self.assertEqual((gif.format, gif.n_frames, gif.size), ("GIF", 2, (80, 40)))
        self.assertEqual(Image.open(io.BytesIO(app.join_images(pair)[0])).size, (40, 60))
        self.assertEqual(Image.open(io.BytesIO(app.join_images(pair, "horizontal")[0])).size, (120, 40))
        self.assertEqual(Image.open(io.BytesIO(app.crop_images(pair[:1], "25", "", "25", "50")[0])).size, (40, 20))
        self.assertEqual(Image.open(io.BytesIO(app.rotate_images(pair[:1], "90")[0])).size, (40, 80))
        icon, mime, count = app.convert_images(pair[:1], "ico")
        self.assertEqual((mime, count), ("image/x-icon", 1))
        self.assertIn((256, 256), Image.open(io.BytesIO(icon)).ico.sizes())


class FileToolTests(unittest.TestCase):
    def test_zip_keeps_files_with_the_same_name(self):
        out = app.make_zip([("a.txt", b"one"), ("a.txt", b"two")])[0]
        archive = zipfile.ZipFile(io.BytesIO(out))
        self.assertEqual(sorted(archive.read(name) for name in archive.namelist()), [b"one", b"two"])

    def test_data_conversions(self):
        def run(name, data, target):
            return app.convert_data([(name, data)], target)[0]

        self.assertEqual(run("a.csv", b"n,t\nAna,1\n", "tsv").decode("utf-8-sig"), "n\tt\r\nAna\t1\r\n")
        self.assertEqual(json.loads(run("a.tsv", b"n\tt\nAna\t1\n", "json")), [{"n": "Ana", "t": "1"}])
        self.assertTrue(run("a.tsv", b"n\tt\nAna\t1\n", "xlsx").startswith(b"PK"))
        parsed = json.loads(run("a.xml", b'<list a="1"><row>x</row><row>y</row></list>', "json"))
        self.assertEqual(parsed, {"list": {"@a": "1", "row": ["x", "y"]}})
        self.assertEqual(json.loads(run("b.xml", run("a.json", json.dumps(parsed).encode(), "xml"), "json")), parsed)
        self.assertIn(b"<_1_bad_key>", run("a.json", b'{"1 bad key": true, "z": 2}', "xml"))

    def test_xml_entity_bombs_are_refused(self):
        bomb = b'<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "bbbbbbbbbb">]><a>&b;</a>'
        with self.assertRaisesRegex(RuntimeError, "entities"):
            app.convert_data([("a.xml", bomb)], "json")

    def test_subtitles_both_ways(self):
        srt = b"1\r\n00:00:01,000 --> 00:00:02,500\r\nHello\r\n\r\n2\r\n00:00:03,000 --> 00:00:04,000\r\nBye\r\n"
        vtt = app.convert_subtitles([("a.srt", srt)])[0]
        self.assertTrue(vtt.startswith(b"WEBVTT\n\n00:00:01.000 --> 00:00:02.500\nHello\n"))
        back = app.convert_subtitles([("a.vtt", vtt)])[0]
        self.assertIn(b"2\n00:00:03,000 --> 00:00:04,000\nBye", back)
        short = app.convert_subtitles([("a.vtt", b"WEBVTT\n\n01:02.000 --> 01:03.000 align:start\nHi\n")])[0]
        self.assertIn(b"00:01:02,000 --> 00:01:03,000\nHi", short)

    def test_qr_code(self):
        png = app.make_qr([("qr.txt", b"https://example.com")])[0]
        self.assertEqual(Image.open(io.BytesIO(png)).format, "PNG")
        self.assertIn(b"<svg", app.make_qr([("qr.txt", b"hello")], "svg")[0])
        with self.assertRaisesRegex(RuntimeError, "Type the text"):
            app.make_qr([("qr.txt", b"  ")])

    def test_epub_to_text_and_pdf(self):
        self.assertIn(b"Once upon a time", app.epub_to_text([("a.epub", epub())])[0])
        book = app.any_to_pdf([("a.epub", epub('<p>Once upon a time</p><img src="file:///etc/passwd"/>'))])[0]
        self.assertIn("Once upon a time", PdfReader(io.BytesIO(book)).pages[0].extract_text())
        with self.assertRaisesRegex(RuntimeError, "EPUB"):
            app.epub_to_text([("a.epub", b"not a book")])


class MediaToolTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        def make(name, *arguments):
            path = Path(folder, name)
            subprocess.run([app.ffmpeg_path(), "-loglevel", "error", *arguments, str(path)], check=True)
            return path.read_bytes()

        with tempfile.TemporaryDirectory() as folder:
            cls.clip = make("a.mp4", "-f", "lavfi", "-i", "testsrc=size=160x120:rate=10", "-f", "lavfi", "-i", "sine",
                            "-t", "2", "-c:v", "mpeg4", "-c:a", "aac")
            cls.silent = make("b.webm", "-f", "lavfi", "-i", "testsrc=size=90x200:rate=15", "-t", "1",
                              "-c:v", "libvpx", "-an")
            cls.sound = make("c.mp3", "-f", "lavfi", "-i", "sine=r=22050", "-t", "1")

    def seconds(self, data):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder, "x")
            path.write_bytes(data)
            return app.media_duration(path)

    def joined(self, function, parts, **options):
        sizes = ",".join(str(len(part)) for part in parts)
        return function(b"".join(parts), "a.mp4", sizes=sizes, **options)[0]

    def test_join_videos_of_different_shapes_with_and_without_sound(self):
        out = self.joined(app.join_videos, [self.clip, self.silent, self.clip])
        self.assertAlmostEqual(self.seconds(out), 5, delta=0.4)

    def test_join_audio(self):
        out = self.joined(app.join_audio, [self.sound, self.clip], extension="wav")
        self.assertAlmostEqual(self.seconds(out), 3, delta=0.3)
        with self.assertRaisesRegex(RuntimeError, "has no sound"):
            self.joined(app.join_audio, [self.sound, self.silent])

    def test_join_refuses_wrong_sizes_and_playlists(self):
        for sizes in ("", "10", "10,10", "abc,1"):
            with self.assertRaises(RuntimeError):
                app.join_audio(self.sound, "a.mp3", sizes=sizes)
        playlist = b"#EXTM3U\n#EXTINF:5,\nfile:///etc/passwd\n#EXT-X-ENDLIST\n"
        with self.assertRaisesRegex(RuntimeError, "could not be read"):
            self.joined(app.join_audio, [playlist, self.sound])

    def test_rotate_speed_volume_and_frames(self):
        self.assertTrue(app.rotate_video(self.clip, "a.mp4", "90")[0])
        self.assertAlmostEqual(self.seconds(app.change_speed(self.clip, "a.mp4", "2")[0]), 1, delta=0.3)
        self.assertTrue(app.change_speed(self.silent, "b.webm", "0.5")[0])
        for change in ("loudness", "-5", "10"):
            self.assertTrue(app.change_volume(self.sound, "c.mp3", change)[0])
        frames = zipfile.ZipFile(io.BytesIO(app.video_frames(self.clip, "a.mp4", "1")[0])).namelist()
        self.assertGreaterEqual(len(frames), 2)


@unittest.skipUnless(app.office_path(), "LibreOffice is not installed")
class OfficeTests(unittest.TestCase):
    def test_powerpoint_to_pdf(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[0])
        slide.shapes.title.text = "Quarterly review"
        output = io.BytesIO()
        deck.save(output)
        out = app.office_files_to_pdf([("deck.pptx", output.getvalue())])[0]
        self.assertIn("Quarterly review", PdfReader(io.BytesIO(out)).pages[0].extract_text())

    def test_documents_cannot_reach_the_network_or_local_files(self):
        hits = []

        class Recorder(BaseHTTPRequestHandler):
            def do_GET(self):
                hits.append(self.path)
                self.send_response(200)
                self.end_headers()
                self.wfile.write(picture())

            do_HEAD = do_OPTIONS = do_PROPFIND = do_GET

            def log_message(self, *args):
                pass

        server = ThreadingHTTPServer(("127.0.0.1", 0), Recorder)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        web = f"http://127.0.0.1:{server.server_port}"
        with tempfile.TemporaryDirectory() as folder:
            secret = Path(folder, "secret.txt")
            secret.write_text("TOPSECRETMARKER")
            page = (f'<html><body><p>visible</p><img src="{web}/image.png"><link rel="stylesheet" href="{web}/s.css">'
                    f'<iframe src="{secret.as_uri()}"></iframe></body></html>').encode()
            flat = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
                'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
                'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
                'xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.2" '
                'office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text>'
                '<text:p>visible</text:p>'
                f'<text:section text:name="s"><text:section-source xlink:href="{secret.as_uri()}"/>'
                '<text:p>x</text:p></text:section>'
                f'<text:section text:name="w"><text:section-source xlink:href="{web}/section.odt"/>'
                '<text:p>y</text:p></text:section>'
                '<text:p><draw:frame svg:width="2cm" svg:height="2cm">'
                f'<draw:image xlink:href="{web}/frame.png"/></draw:frame></text:p>'
                '</office:text></office:body></office:document>'
            ).encode()
            rtf = (r"{\rtf1 visible {\field{\*\fldinst INCLUDEPICTURE " + f'"{web}/rtf.png"' + r"}{\fldrslt }}}").encode()
            for name, data in (("page.doc", page), ("links.odt", flat), ("field.rtf", rtf)):
                with self.subTest(name=name):
                    try:
                        out = app.office_to_pdf(data, name)
                    except RuntimeError:
                        continue  # refusing the file is safe too
                    text = "".join(page.extract_text() for page in PdfReader(io.BytesIO(out)).pages)
                    self.assertNotIn("TOPSECRETMARKER", text)
        self.assertEqual(hits, [])


class NewRouteTests(unittest.TestCase):
    def test_every_route_has_a_function_and_the_page_only_calls_known_routes(self):
        import re

        called = set(re.findall(r'"(/api/(?:video|audio|image|any|lock|unlock|crop|pdf-pictures|'
                                r'pictures|zip|data|subtitles|qr|epub|office)[a-z-]*)"', app.PAGE))
        single = {"/api/image-convert", "/api/images-to-pdf"}
        self.assertEqual(called - set(app.MEDIA_ROUTES) - single, set())

    def test_a_route_works_over_http_with_a_password_header(self):
        server = app.AppServer(("127.0.0.1", 0), app.Handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        body = (b"--x\r\nContent-Disposition: form-data; name=\"files\"; filename=\"a.pdf\"\r\n\r\n" + pdf()
                + b"\r\n--x--\r\n")
        request = urllib.request.Request(
            f"http://127.0.0.1:{server.server_port}/api/lock-pdf", data=body,
            headers={"Content-Type": "multipart/form-data; boundary=x", "X-Password": "caf%C3%A9"})
        with urllib.request.urlopen(request, timeout=30) as response:
            self.assertTrue(PdfReader(io.BytesIO(response.read())).decrypt("café"))


if __name__ == "__main__":
    unittest.main()
