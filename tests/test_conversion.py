import subprocess
import sys
import tempfile
import unittest
import zlib
from io import BytesIO
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from pdf2pptx_det import convert


def make_pdf(path, text_render_mode=0, cropbox=b"", media_box=b"[0 0 200 200]", clip=False,
             graphics=b"", resources=b"", annotation=False, text_scale=100, image_size=(2, 2),
             prefix=b""):
    image = zlib.compress(bytes([255, 0, 0] * (image_size[0] * image_size[1])))
    content = (
        prefix + (b"q 30 140 30 20 re W n\n" if clip else b"")
        + f"BT /F1 20 Tf {text_render_mode} Tr {text_scale} Tz 30 150 Td (Hello PDF) Tj ET\n".encode()
        + (b"Q\n" if clip else b"")
        + b"q 40 0 0 40 80 50 cm /Im0 Do Q\n" + graphics
    )
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 7 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox " + media_box + b" " + cropbox
        + b" /Resources << /Font << /F1 4 0 R >> /XObject << /Im0 5 0 R >> " + resources
        + b" >> /Contents 6 0 R " + (b"/Annots [8 0 R]" if annotation else b"") + b" >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        f"<< /Type /XObject /Subtype /Image /Width {image_size[0]} /Height {image_size[1]} ".encode()
        + b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length "
        + str(len(image)).encode() + b" >>\nstream\n" + image + b"\nendstream",
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"endstream",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 200] /Resources << >> >>",
    ]
    if annotation:
        appearance = b"0 1 0 rg 0 0 20 20 re f\n"
        objects.extend([
            b"<< /Type /Annot /Subtype /Square /Rect [130 30 150 50] /F 4 /AP << /N 9 0 R >> >>",
            b"<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << >> /Length "
            + str(len(appearance)).encode() + b" >>\nstream\n" + appearance + b"endstream",
        ])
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
        picture = next(s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE)
        self.assertEqual((picture.left.pt, picture.top.pt, picture.width.pt, picture.height.pt), (80, 110, 40, 40))
        with Image.open(BytesIO(picture.image.blob)) as image:
            self.assertEqual(image.getpixel((0, 0))[:3], (255, 0, 0))
        self.assertEqual(len(presentation.slides[1].shapes), 0)

    def test_white_page_rectangle_is_not_added(self):
        make_pdf(self.pdf, prefix=b"1 1 1 rg 0 0 200 200 re f\n")
        convert(self.pdf, self.pptx, dpi=72)
        presentation = Presentation(self.pptx)
        self.assertEqual(
            [shape.shape_type for shape in presentation.slides[0].shapes],
            [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE],
        )
        for slide in presentation.slides:
            self.assertFalse(slide._element.xpath("./p:cSld/p:bg"))

    def test_meaningful_white_shapes_are_preserved(self):
        make_pdf(self.pdf, graphics=(
            b"1 1 1 rg 10 20 30 40 re f\n"
            b"1 1 1 rg 0 0 200 200 re f\n"
        ))
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(len(shapes), 4)
        self.assertEqual([str(shape.fill.fore_color.rgb) for shape in list(shapes)[2:]], ["FFFFFF", "FFFFFF"])

    def test_white_rectangle_covering_cropped_page_is_not_added(self):
        make_pdf(self.pdf, cropbox=b"/CropBox [20 30 180 170]", prefix=b"1 1 1 rg 0 0 200 200 re f\n")
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual([shape.shape_type for shape in shapes], [MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE])

    def test_white_rectangle_with_inset_is_preserved(self):
        make_pdf(self.pdf, prefix=b"1 1 1 rg 1 1 198 198 re f\n")
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(shapes[0].shape_type, MSO_SHAPE_TYPE.AUTO_SHAPE)

    def test_stroked_white_page_rectangle_is_preserved(self):
        make_pdf(self.pdf, prefix=b"1 1 1 rg 0 0 0 RG 0 0 200 200 re B\n")
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(len(shapes), 3)

    def test_white_triangle_covering_page_bounds_is_preserved(self):
        make_pdf(self.pdf, prefix=b"1 1 1 rg 0 0 m 200 0 l 0 200 l h f\n")
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(shapes[0].shape_type, MSO_SHAPE_TYPE.FREEFORM)

    def test_invisible_text_is_not_made_visible(self):
        make_pdf(self.pdf, text_render_mode=3)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertFalse(any(shape.has_text_frame for shape in shapes))
        with Image.open(BytesIO(shapes[0].image.blob)) as image:
            self.assertEqual(image.getpixel((0, 0))[:3], (255, 0, 0))

    def test_cropbox_coordinates(self):
        make_pdf(self.pdf, cropbox=b"/CropBox [20 30 180 170]")
        convert(self.pdf, self.pptx, dpi=72)
        presentation = Presentation(self.pptx)
        self.assertEqual((presentation.slide_width.pt, presentation.slide_height.pt), (160, 140))
        shapes = presentation.slides[0].shapes
        text = next(shape for shape in shapes if shape.has_text_frame)
        self.assertAlmostEqual(text.left.pt, 11.54, places=1)
        picture = next(s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE)
        self.assertEqual((picture.left.pt, picture.top.pt), (60, 80))

    def test_clipped_text_remains_in_picture(self):
        make_pdf(self.pdf, clip=True)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertFalse(any(shape.has_text_frame for shape in shapes))
        picture = shapes[0]
        self.assertLess(picture.width.pt, 40)
        with Image.open(BytesIO(picture.image.blob)) as image:
            self.assertIsNotNone(image.getchannel("A").getbbox())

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
        self.assertTrue(all(shape.width.pt < 140 and shape.height.pt < 170 for shape in shapes))

    def test_native_shapes_and_paint_order(self):
        make_pdf(self.pdf, graphics=(
            b"0 1 0 rg 10 20 30 40 re f\n"
            b"0 0 1 RG 2 w 15 100 m 90 100 l S\n"
            b"1 0 0 rg 50 20 m 70 20 l 60 40 l h f\n"
        ))
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual([s.shape_type for s in shapes], [
            MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.AUTO_SHAPE,
            MSO_SHAPE_TYPE.LINE, MSO_SHAPE_TYPE.FREEFORM,
        ])
        rect, line, triangle = shapes[2], shapes[3], shapes[4]
        self.assertEqual((rect.left.pt, rect.top.pt, rect.width.pt, rect.height.pt), (10, 140, 30, 40))
        self.assertEqual(str(rect.fill.fore_color.rgb), "00FF00")
        self.assertEqual(str(line.line.color.rgb), "0000FF")
        self.assertEqual(line.line.width.pt, 2)
        self.assertEqual(str(triangle.fill.fore_color.rgb), "FF0000")

    def test_transformed_paths_and_curves(self):
        make_pdf(self.pdf, graphics=(
            b"q 2 0 0 2 10 5 cm 1 0 0 rg 10 20 30 40 re f Q\n"
            b"0 0 0 RG 10 70 m 30 120 70 120 90 70 c S\n"
        ))
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        rect, curve = shapes[2], shapes[3]
        self.assertEqual((rect.left.pt, rect.top.pt, rect.width.pt, rect.height.pt), (30, 75, 60, 80))
        self.assertEqual(curve.shape_type, MSO_SHAPE_TYPE.FREEFORM)
        self.assertGreater(len(curve.element.xpath(".//a:lnTo")), 2)

    def test_dashed_path_rasterized_separately(self):
        make_pdf(self.pdf, graphics=b"[4 3] 0 d 0 0 0 RG 3 w 10 20 m 90 20 l S\n")
        convert(self.pdf, self.pptx, dpi=144)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(shapes[-1].shape_type, MSO_SHAPE_TYPE.PICTURE)
        self.assertLess(shapes[-1].width.pt, 100)
        self.assertLess(shapes[-1].height.pt, 10)
        with Image.open(BytesIO(shapes[-1].image.blob)) as image:
            self.assertGreater(image.getchannel("A").getextrema()[1], 0)

    def test_text_clipping_preserves_affected_graphics(self):
        make_pdf(self.pdf, text_render_mode=7, graphics=b"1 0 0 rg 0 0 200 200 re f\n")
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(len(shapes), 1)
        with Image.open(BytesIO(shapes[0].image.blob)) as image:
            self.assertEqual(image.getpixel((10, 10))[:3], (255, 255, 255))

    def test_blending_preserves_backdrop(self):
        make_pdf(self.pdf, resources=b"/ExtGState << /M << /BM /Multiply >> >>", graphics=(
            b"1 0 0 rg 10 10 100 100 re f /M gs 0 0 1 rg 10 10 100 100 re f\n"
        ))
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(len(shapes), 1)
        with Image.open(BytesIO(shapes[0].image.blob)) as image:
            self.assertEqual(image.getpixel((20, 180))[:3], (0, 0, 0))

    def test_annotation_is_preserved_as_separate_picture(self):
        make_pdf(self.pdf, annotation=True)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(shapes[-1].shape_type, MSO_SHAPE_TYPE.PICTURE)
        self.assertEqual((shapes[-1].left.pt, shapes[-1].top.pt), (130, 150))
        with Image.open(BytesIO(shapes[-1].image.blob)) as image:
            self.assertEqual(image.getpixel((10, 10))[:3], (0, 255, 0))

    def test_horizontally_scaled_text_is_rasterized(self):
        make_pdf(self.pdf, text_scale=50)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertFalse(any(shape.has_text_frame for shape in shapes))
        self.assertEqual(shapes[0].shape_type, MSO_SHAPE_TYPE.PICTURE)

    def test_stretched_image_rasterization_is_bounded(self):
        make_pdf(self.pdf, image_size=(10000, 1))
        convert(self.pdf, self.pptx, dpi=144)
        shapes = Presentation(self.pptx).slides[0].shapes
        picture = next(s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE)
        with Image.open(BytesIO(picture.image.blob)) as image:
            self.assertLessEqual(max(image.size), 80)

    def test_many_complex_objects_use_one_fallback(self):
        make_pdf(self.pdf, graphics=b"[4 3] 0 d\n" + b"0 0 m 100 100 l S\n" * 120)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(len(shapes), 1)
        self.assertEqual(shapes[0].shape_type, MSO_SHAPE_TYPE.PICTURE)

    def test_many_simple_paths_remain_editable(self):
        make_pdf(self.pdf, graphics=b"10 10 m 100 100 l S\n" * 120)
        convert(self.pdf, self.pptx, dpi=72)
        shapes = Presentation(self.pptx).slides[0].shapes
        self.assertEqual(sum(shape.shape_type == MSO_SHAPE_TYPE.LINE for shape in shapes), 120)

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
