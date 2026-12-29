import io
import random
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from PIL import Image
from pypdf import PdfReader

import pdf_converter_app as app


def noise(size=(900, 700), kind="JPEG", **options):
    """A picture that does not compress well, so shrinking it is measurable."""
    image = Image.frombytes("RGB", size, random.Random(1).randbytes(size[0] * size[1] * 3))
    output = io.BytesIO()
    image.save(output, kind, **options)
    return output.getvalue()


class TargetSizeTests(unittest.TestCase):
    def test_target_is_read_as_megabytes(self):
        self.assertIsNone(app.parse_target(""))
        self.assertEqual(app.parse_target("1,5"), int(1.5 * 1048576))
        for bad in ("abc", "0", "-1", "20000"):
            with self.assertRaises(RuntimeError):
                app.parse_target(bad)

    def test_pictures_fit_under_the_target_and_keep_their_format(self):
        for name, kind in (("a.jpg", "JPEG"), ("a.png", "PNG"), ("a.webp", "WEBP")):
            with self.subTest(kind=kind):
                out = app.compress_images([(name, noise(kind=kind))], target="0.1")[0]
                self.assertLessEqual(len(out), app.parse_target("0.1"))
                self.assertEqual(Image.open(io.BytesIO(out)).format, kind)
        small = noise((40, 40))
        self.assertEqual(app.compress_images([("s.jpg", small)], target="1")[0], small)

    def test_pdf_fits_when_it_can_and_says_so_when_it_cannot(self):
        pdf = app.images_to_pdf([("a.jpg", noise((2000, 1500), quality=95))])[0]
        out, pages, _ = app.compress_pdf_to(pdf, app.parse_target("0.5"))
        self.assertEqual((pages, len(PdfReader(io.BytesIO(out)).pages)), (1, 1))
        self.assertLessEqual(len(out), app.parse_target("0.5"))
        out, _, note = app.compress_pdf_to(pdf, 100)
        self.assertLess(len(out), len(pdf))
        self.assertIn("Could not get under", note)


class MediaCompressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        def make(name, *arguments):
            path = Path(folder, name)
            subprocess.run([app.ffmpeg_path(), "-loglevel", "error", *arguments, str(path)], check=True)
            return path.read_bytes()

        with tempfile.TemporaryDirectory() as folder:
            cls.video = make("v.mp4", "-f", "lavfi", "-i", "testsrc2=size=640x480:rate=30", "-f", "lavfi", "-i", "sine",
                             "-t", "4", "-c:v", "libx264", "-b:v", "4M", "-c:a", "aac")
            cls.sound = make("a.wav", "-f", "lavfi", "-i", "sine", "-t", "3")
            cls.gif = make("g.gif", "-f", "lavfi", "-i", "testsrc2=size=900x600:rate=25", "-t", "2")

    def test_video_fits_under_the_target(self):
        out, mime, _, _ = app.compress_video(self.video, "v.mp4", target="0.5")
        self.assertEqual(mime, "video/mp4")
        self.assertLessEqual(len(out), app.parse_target("0.5"))
        with self.assertRaisesRegex(RuntimeError, "at least about"):
            app.compress_video(self.video, "v.mp4", target="0.02")
        self.assertEqual(app.compress_video(self.video, "v.mp4", target="500")[0], self.video)

    def test_audio_gets_smaller(self):
        for level in ("light", "recommended", "strong"):
            with self.subTest(level=level):
                out, _, name, _ = app.compress_audio(self.sound, "a.wav", level)
                self.assertEqual(name, "a_compressed.mp3")
                self.assertLess(len(out), len(self.sound) / 3)

    def test_gif_gets_smaller_and_keeps_its_length(self):
        out = app.compress_gif(self.gif, "g.gif", "strong")[0]
        self.assertLess(len(out), len(self.gif))
        image = Image.open(io.BytesIO(out))
        self.assertEqual(image.width, 420)
        total = 0
        for frame in range(image.n_frames):
            image.seek(frame)
            total += image.info["duration"]
        self.assertAlmostEqual(total / 1000, 2, delta=0.3)
        with self.assertRaisesRegex(RuntimeError, "Choose a GIF"):
            app.compress_gif(self.video, "v.mp4")


class OfficeCompressionTests(unittest.TestCase):
    def test_pictures_inside_a_document_shrink_and_it_still_opens(self):
        document = Document()
        document.add_paragraph("Keep this text")
        document.add_picture(io.BytesIO(noise((3000, 2000), quality=95)))
        output = io.BytesIO()
        document.save(output)
        before = output.getvalue()
        out, mime, name, note = app.compress_office([("r.docx", before)], "strong")
        self.assertEqual((mime, name), (app.DOCX_MIME, "r_compressed.docx"))
        self.assertLess(len(out), len(before) / 2)
        self.assertIn("1 picture shrunk", note)
        reopened = Document(io.BytesIO(out))
        self.assertEqual(reopened.paragraphs[0].text, "Keep this text")
        self.assertEqual(reopened.inline_shapes[0].width, document.inline_shapes[0].width)

    def test_other_files_are_refused(self):
        with self.assertRaisesRegex(RuntimeError, "damaged"):
            app.compress_office([("r.docx", b"not a zip")])


class ArchiveTests(unittest.TestCase):
    FILES = [("a.txt", b"one"), ("a.txt", b"two")]

    def contents(self, plain):
        archive = zipfile.ZipFile(io.BytesIO(plain))
        return sorted(archive.read(name) for name in archive.namelist())

    def test_locked_zip_and_7z_open_only_with_the_password(self):
        for kind in ("zip", "7z"):
            with self.subTest(kind=kind):
                locked = app.make_zip(self.FILES, kind, "pä ss")[0]
                self.assertNotIn(b"one", locked)
                opened = app.unpack_archive([(f"x.{kind}", locked)], "pä ss")[0]
                self.assertEqual(self.contents(opened), [b"one", b"two"])
                with self.assertRaisesRegex(RuntimeError, "locked"):
                    app.unpack_archive([(f"x.{kind}", locked)], "")
                with self.assertRaisesRegex(RuntimeError, "(?i)password"):
                    app.unpack_archive([(f"x.{kind}", locked)], "wrong")

    def test_plain_7z_round_trip(self):
        packed = app.make_zip(self.FILES, "7z")[0]
        self.assertEqual(self.contents(app.unpack_archive([("x.7z", packed)])[0]), [b"one", b"two"])

    def test_entry_names_cannot_climb_out(self):
        for name in ("../../etc/passwd", "/etc/passwd", "..\\..\\evil.exe", "C:\\evil.exe"):
            safe = app.archive_path(name)
            self.assertNotIn("..", safe.split("/"))
            self.assertFalse(safe.startswith("/"))
            self.assertNotIn(":", safe)

    def test_archives_that_unpack_too_large_are_refused(self):
        original = app.MAX_UNPACKED_BYTES
        self.addCleanup(setattr, app, "MAX_UNPACKED_BYTES", original)
        app.MAX_UNPACKED_BYTES = 1000
        big = [("big.bin", bytes(100_000))]
        for kind in ("zip", "7z"):
            with self.subTest(kind=kind), self.assertRaisesRegex(RuntimeError, "too much data"):
                app.unpack_archive([(f"x.{kind}", app.make_zip(big, kind, "p")[0])], "p")


if __name__ == "__main__":
    unittest.main()
