import subprocess
import sys
import tempfile
import unittest
import zlib
from io import BytesIO
from pathlib import Path

from PIL import Image
from pptx import Presentation

from pdf2pptx_det import convert
from pdf2pptx_det.converter import _color


def make_pdf(path, text_render_mode=0, cropbox=b"", media_box=b"[0 0 200 200]", clip=False):
    image = zlib.compress(bytes([255, 0, 0] * 4))
    content = (
        (b"q 30 140 30 20 re W n\n" if clip else b"")
        + f"BT /F1 20 Tf {text_render_mode} Tr 30 150 Td (Hello PDF) Tj ET\n".encode()
        + (b"Q\n" if clip else b"")
        + b"q 40 0 0 40 80 50 cm /Im0 Do Q\n"
    )
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 7 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox " + media_box + b" " + cropbox
        + b" /Resources << /Font << /F1 4 0 R >> /XObject << /Im0 5 0 R >> >> /Contents 6 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length "
        + str(len(image)).encode() + b" >>\nstream\n" + image + b"\nendstream",
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"endstream",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 200] /Resources << >> >>",
    ]
    data = b"%PDF-1.4\n"
    offsets = []
    for number, obj in enumerate(objects, 1):
        offsets.append(len(data))
        data += f"{number} 0 obj\n".encode() + obj + b"\nendobj\n"
    xref = len(data)
    data += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode()
    data += b"".join(f"{offset:010d} 00000 n \n".encode() for offset in offsets)
    data += f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    path.write_bytes(data)


class ConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.pdf = Path(self.temp.name) / "input.pdf"
        self.pptx = self.pdf.with_suffix(".pptx")
        make_pdf(self.pdf)

    def test_convert_preserves_pages_text_and_images(self):
        convert(self.pdf, self.pptx, dpi=72)
        presentation = Presentation(self.pptx)
        self.assertEqual(len(presentation.slides), 2)
        self.assertEqual(presentation.slide_width.pt, 200)
        self.assertEqual(presentation.slide_height.pt, 200)
        shapes = presentation.slides[0].shapes
        self.assertEqual(" ".join(s.text for s in shapes if s.has_text_frame), "Hello PDF")
        picture = shapes[0]
        with Image.open(BytesIO(picture.image.blob)) as image:
            self.assertEqual(image.getpixel((100, 130))[:3], (255, 0, 0))
            self.assertEqual(image.getpixel((35, 40))[:3], (255, 255, 255))
        self.assertEqual(presentation.slides[1].shapes[0].left.pt, 50)

    def test_invisible_text_is_not_made_visible(self):
        make_pdf(self.pdf, text_render_mode=3)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertFalse(any(shape.has_text_frame for shape in shapes))
        with Image.open(BytesIO(shapes[0].image.blob)) as image:
            self.assertEqual(image.getpixel((100, 130))[:3], (255, 0, 0))

    def test_cropbox_coordinates(self):
        make_pdf(self.pdf, cropbox=b"/CropBox [20 30 180 170]")
        convert(self.pdf, self.pptx, dpi=72)
        presentation = Presentation(self.pptx)
        self.assertEqual((presentation.slide_width.pt, presentation.slide_height.pt), (160, 140))
        shapes = presentation.slides[0].shapes
        text = next(shape for shape in shapes if shape.has_text_frame)
        self.assertAlmostEqual(text.left.pt, 10)
        with Image.open(BytesIO(shapes[0].image.blob)) as image:
            self.assertEqual(image.size, (160, 140))
            self.assertEqual(image.getpixel((80, 100))[:3], (255, 0, 0))

    def test_clipped_text_remains_in_picture(self):
        make_pdf(self.pdf, clip=True)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertFalse(any(shape.has_text_frame for shape in shapes))

    def test_cropbox_outside_media_box(self):
        make_pdf(self.pdf, cropbox=b"/CropBox [-10 -10 180 170]")
        convert(self.pdf, self.pptx, dpi=72)
        presentation = Presentation(self.pptx)
        self.assertEqual((presentation.slide_width.pt, presentation.slide_height.pt), (180, 170))
        self.assertTrue(any(shape.has_text_frame for shape in presentation.slides[0].shapes))

    def test_small_page_is_scaled_to_powerpoint_minimum(self):
        make_pdf(self.pdf, media_box=b"[0 0 40 20]")
        convert(self.pdf, self.pptx, dpi=72)
        presentation = Presentation(self.pptx)
        self.assertEqual((presentation.slide_width.pt, presentation.slide_height.pt), (144, 72))

    def test_rotated_page_uses_rendered_text(self):
        make_pdf(self.pdf, cropbox=b"/CropBox [10 20 180 160] /Rotate 90")
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertFalse(any(shape.has_text_frame for shape in shapes))
        with Image.open(BytesIO(shapes[0].image.blob)) as image:
            self.assertEqual(image.size, (140, 170))

    def test_unsupported_colors_are_not_treated_as_rgb(self):
        self.assertIsNone(_color(("pattern",)))
        self.assertIsNone(_color((0, 0, 0, 1)))

    def test_cli_and_invalid_input(self):
        result = subprocess.run(
            [sys.executable, "-m", "pdf2pptx_det", str(self.pdf), "--dpi", "72"],
            capture_output=True, text=True,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertTrue(self.pptx.is_file())
        result = subprocess.run(
            [sys.executable, "-m", "pdf2pptx_det", str(self.pdf), "--dpi", "0"],
            capture_output=True, text=True,
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("dpi must be greater than zero", result.stderr)
        with self.assertRaises(ValueError):
            convert(self.pdf, self.pdf)


if __name__ == "__main__":
    unittest.main()
