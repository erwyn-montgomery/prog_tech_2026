import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import av
from docx import Document
from openpyxl import Workbook
from PIL import Image
from PIL.ExifTags import Base
from pptx import Presentation
from pypdf import PdfWriter

import info


class MetadataTest(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def test_images(self):
        first = Image.new("RGB", (48, 32), "red")
        second = Image.new("RGB", first.size, "blue")
        for ext in ("jpg", "png", "gif", "webp"):
            with self.subTest(ext=ext):
                path = self.root / f"picture.{ext}"
                animated = ext in ("gif", "webp")
                if animated:
                    first.save(path, save_all=True, append_images=[second], duration=[100, 200])
                else:
                    first.save(path)
                data = info.READERS[ext](path)
                self.assertEqual((data["width"], data["height"]), first.size)
                self.assertEqual(data["frames"], 2 if animated else 1)
                self.assertEqual(data.get("duration_seconds"), 0.3 if animated else None)

    def test_jpeg_exif(self):
        path = self.root / "camera.JPG"
        exif = Image.Exif()
        exif[Base.Model] = "Example"
        exif[Base.Orientation] = 6
        Image.new("RGB", (64, 32)).save(path, exif=exif, dpi=(300, 300))
        data = info.get_image(path)
        self.assertEqual(data["camera_model"], "Example")
        self.assertEqual(data["orientation"], 6)
        self.assertEqual(data["dpi_x"], 300)

    def test_video_containers(self):
        for ext in ("mp4", "mkv", "mov", "avi", "webm"):
            with self.subTest(ext=ext):
                path = self.root / f"clip.{ext}"
                codec = "libvpx-vp9" if ext == "webm" else "mpeg4"
                with av.open(str(path), "w") as out:
                    stream = out.add_stream(codec, rate=5)
                    stream.codec_context.width = 64
                    stream.codec_context.height = 48
                    for _ in range(5):
                        frame = av.VideoFrame.from_image(Image.new("RGB", (64, 48)))
                        out.mux(stream.encode(frame))
                    out.mux(stream.encode())
                data = info.READERS[ext](path)
                self.assertEqual((data["width"], data["height"]), (64, 48))
                self.assertEqual(data["fps"], 5)
                self.assertEqual(data["video_codec"], "vp9" if ext == "webm" else "mpeg4")
                self.assertAlmostEqual(data["duration_seconds"], 1, places=2)
                self.assertIsNone(data["audio_codec"])

    def test_office_properties(self):
        doc = Document()
        doc.core_properties.author = "Анна"
        doc.add_paragraph("Два слова")
        doc.save(self.root / "a.docx")
        data = info.get_docx(self.root / "a.docx")
        self.assertEqual(data["author"], "Анна")
        self.assertEqual(data["words"], 2)

        deck = Presentation()
        deck.slides.add_slide(deck.slide_layouts[6])
        deck.save(self.root / "a.pptx")
        self.assertEqual(info.get_pptx(self.root / "a.pptx")["slides"], 1)

        book = Workbook()
        book.create_sheet("План, факт")
        book.save(self.root / "a.xlsx")
        data = info.get_xlsx(self.root / "a.xlsx")
        self.assertEqual(data["sheets"], 2)
        self.assertEqual(json.loads(data["sheet_names"]), book.sheetnames)

    def test_pdf(self):
        pdf = PdfWriter()
        pdf.add_blank_page(100, 200)
        pdf.add_metadata({"/Title": "Конспект"})
        path = self.root / "a.pdf"
        pdf.write(str(path))
        data = info.get_pdf(path)
        self.assertEqual(data["pages"], 1)
        self.assertEqual(data["title"], "Конспект")
        self.assertFalse(data["encrypted"])

        pdf.encrypt("password")
        pdf.write(str(path))
        data = info.get_pdf(path)
        self.assertTrue(data["encrypted"])
        self.assertIsNone(data.get("pages"))

    def test_text_formats(self):
        path = self.root / "a.txt"
        path.write_text("Раз два\nтри", encoding="utf-8-sig")
        data = info.get_txt(path)
        self.assertEqual((data["lines"], data["words"], data["characters"]), (2, 3, 11))

        path = self.root / "a.rtf"
        path.write_bytes(rb"{\rtf1\ansi{\info{\author Anna}}one\par two}")
        data = info.get_rtf(path)
        self.assertEqual(data["author"], "Anna")
        self.assertEqual(data["words"], 2)

        path = self.root / "a.html"
        path.write_text('<meta charset="utf-8"><title>Тест</title><a href="/">Домой</a>',
                        encoding="utf-8")
        data = info.get_html(path)
        self.assertEqual(data["title"], "Тест")
        self.assertEqual(data["links"], 1)
