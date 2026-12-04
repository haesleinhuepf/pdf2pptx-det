from io import BytesIO
from pathlib import Path

import pdfplumber
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_raw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Pt


def _color(value):
    if isinstance(value, (int, float)):
        value = (value,)
    if not isinstance(value, (tuple, list)):
        return None
    if len(value) == 1:
        value = value * 3
    if len(value) != 3:
        return None
    return RGBColor(*(round(max(0, min(1, component)) * 255) for component in value))


def convert(input_path, output_path, *, dpi=150):
    """Convert a PDF file to a PowerPoint presentation.

    All slides share the first page's dimensions; other page sizes are
    proportionally fitted and centered. Graphics are rendered as a background
    image, while extractable horizontal text is placed in editable text boxes.
    """
    input_path, output_path = Path(input_path), Path(output_path)
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output must be different files")
    if dpi <= 0:
        raise ValueError("dpi must be greater than zero")

    with pdfplumber.open(input_path) as source, pdfium.PdfDocument(input_path) as document:
        if not source.pages:
            raise ValueError("The PDF has no pages")
        presentation = Presentation()
        first_page = document[0]
        slide_width, slide_height = first_page.get_size()
        first_page.close()
        slide_scale = min(1, 4032 / slide_width, 4032 / slide_height)
        slide_width *= slide_scale
        slide_height *= slide_scale
        presentation.slide_width = Pt(slide_width)
        presentation.slide_height = Pt(slide_height)

        for index, source_page in enumerate(source.pages):
            page = document[index]
            try:
                width, height = page.get_size()
                scale = min(slide_width / width, slide_height / height)
                left = (slide_width - width * scale) / 2
                top = (slide_height - height * scale) / 2
                slide = presentation.slides.add_slide(presentation.slide_layouts[6])

                crop = source_page.cropbox
                cropped = source_page.crop(crop)
                words = cropped.extract_words(
                    extra_attrs=["fontname", "size", "non_stroking_color", "upright"]
                )
                objects = list(page.get_objects(filter=[pdfium_raw.FPDF_PAGEOBJ_TEXT]))
                editable = (
                    bool(words)
                    and bool(objects)
                    and all(word["upright"] for word in words)
                    and all(
                        pdfium_raw.FPDFTextObj_GetTextRenderMode(obj) == pdfium_raw.FPDF_TEXTRENDERMODE_FILL
                        for obj in objects
                    )
                )
                if editable:
                    for obj in reversed(objects):
                        page.remove_obj(obj)
                        obj.close()

                bitmap = page.render(scale=dpi / 72)
                try:
                    image = BytesIO()
                    bitmap.to_pil().save(image, format="PNG")
                    image.seek(0)
                    slide.shapes.add_picture(
                        image, Pt(left), Pt(top), width=Pt(width * scale), height=Pt(height * scale)
                    )
                finally:
                    bitmap.close()

                if editable:
                    for word in words:
                        x = left + (word["x0"] - crop[0]) * scale
                        y = top + (word["top"] - crop[1]) * scale
                        w = max(word["x1"] - word["x0"], 1) * scale
                        h = max(word["bottom"] - word["top"], word["size"]) * scale
                        shape = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w * 1.15), Pt(h * 1.25))
                        frame = shape.text_frame
                        frame.word_wrap = False
                        frame.auto_size = MSO_AUTO_SIZE.NONE
                        frame.margin_left = frame.margin_right = 0
                        frame.margin_top = frame.margin_bottom = 0
                        run = frame.paragraphs[0].add_run()
                        run.text = word["text"]
                        run.font.size = Pt(word["size"] * scale)
                        font_name = word["fontname"].split("+")[-1]
                        run.font.name = font_name
                        run.font.bold = "bold" in font_name.lower()
                        run.font.italic = any(style in font_name.lower() for style in ("italic", "oblique"))
                        color = _color(word["non_stroking_color"])
                        if color is not None:
                            run.font.color.rgb = color
            finally:
                page.close()
        presentation.save(output_path)
