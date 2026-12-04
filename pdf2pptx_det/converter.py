import math
from pathlib import Path

import pypdfium2 as pdfium
import pypdfium2.raw as raw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Pt

from .graphics import (
    _add_rendered_page, _clipped, _image, _inside, _path, _point, _render_object, _rgba,
    _white_page_rectangle,
)


def _complex_object(obj, bbox):
    if _clipped(obj) or not _inside(obj, bbox):
        return True
    matrix = obj.get_matrix()
    if obj.type == raw.FPDF_PAGEOBJ_PATH:
        if raw.FPDFPageObj_GetDashCount(obj) > 0:
            return True
        if abs(matrix.a * matrix.c + matrix.b * matrix.d) > 0.001 or abs(
            math.hypot(matrix.a, matrix.b) - math.hypot(matrix.c, matrix.d)
        ) > 0.001:
            return True
        segments = (raw.FPDFPath_GetPathSegment(obj, i) for i in range(raw.FPDFPath_CountSegments(obj)))
        return sum(raw.FPDFPathSegment_GetType(segment) == raw.FPDF_SEGMENT_MOVETO for segment in segments) > 1
    if obj.type in (raw.FPDF_PAGEOBJ_TEXT, raw.FPDF_PAGEOBJ_IMAGE):
        return (
            abs(matrix.b) > 0.001 or abs(matrix.c) > 0.001 or matrix.a <= 0 or matrix.d <= 0
            or obj.type == raw.FPDF_PAGEOBJ_TEXT and (
                abs(matrix.a - matrix.d) > 0.001
                or raw.FPDFTextObj_GetTextRenderMode(obj) not in (
                    raw.FPDF_TEXTRENDERMODE_FILL, raw.FPDF_TEXTRENDERMODE_INVISIBLE
                )
            )
        )
    return True


def _text(obj, slide, bbox, left, top, scale):
    mode = raw.FPDFTextObj_GetTextRenderMode(obj)
    if mode == raw.FPDF_TEXTRENDERMODE_INVISIBLE:
        return True
    matrix = obj.get_matrix()
    color = _rgba(obj, raw.FPDFPageObj_GetFillColor)
    if (
        mode != raw.FPDF_TEXTRENDERMODE_FILL or _clipped(obj) or not _inside(obj, bbox)
        or abs(matrix.b) > 0.001 or abs(matrix.c) > 0.001 or matrix.a <= 0 or matrix.d <= 0
        or abs(matrix.a - matrix.d) > 0.001
        or color is None or color[3] != 255
    ):
        return False
    text = obj.extract()
    if not text:
        return True
    if "\ufffd" in text or "(cid:" in text or any(ord(char) < 32 for char in text):
        return False
    x0, y0, x1, y1 = obj.get_bounds()
    if x1 <= x0 or y1 <= y0:
        return False
    x, y = _point(x0, y1, bbox, left, top, scale)
    size = obj.get_font_size() * math.hypot(matrix.c, matrix.d) * scale
    shape = slide.shapes.add_textbox(
        Pt(x), Pt(y), Pt((x1 - x0) * scale * 1.15), Pt(max((y1 - y0) * scale, size) * 1.25)
    )
    frame = shape.text_frame
    frame.word_wrap = False
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_right = 0
    frame.margin_top = frame.margin_bottom = 0
    run = frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size)
    font = obj.get_font()
    font_name = (font.get_base_name() or "").split("+")[-1]
    run.font.name = font_name
    run.font.bold = "bold" in font_name.lower()
    run.font.italic = any(style in font_name.lower() for style in ("italic", "oblique"))
    run.font.color.rgb = RGBColor(*color[:3])
    return True


def convert(input_path, output_path, *, dpi=150):
    """Convert PDF pages to slides with editable text, paths, and images."""
    input_path, output_path = Path(input_path), Path(output_path)
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output must be different files")
    if dpi <= 0:
        raise ValueError("dpi must be greater than zero")

    with pdfium.PdfDocument(input_path) as document:
        if not len(document):
            raise ValueError("The PDF has no pages")
        presentation = Presentation()
        first_page = document[0]
        slide_width, slide_height = first_page.get_size()
        first_page.close()
        slide_scale = min(max(1, 72 / slide_width, 72 / slide_height), 4032 / slide_width, 4032 / slide_height)
        slide_width = max(72, slide_width * slide_scale)
        slide_height = max(72, slide_height * slide_scale)
        presentation.slide_width = Pt(slide_width)
        presentation.slide_height = Pt(slide_height)

        for index in range(len(document)):
            page = document[index]
            try:
                width, height = page.get_size()
                scale = min(slide_width / width, slide_height / height)
                left = (slide_width - width * scale) / 2
                top = (slide_height - height * scale) / 2
                slide = presentation.slides.add_slide(presentation.slide_layouts[6])
                bbox = page.get_bbox()
                textpage = page.get_textpage()
                try:
                    objects = list(page.get_objects(max_depth=1, textpage=textpage))
                    page_fallback = (
                        any(
                            obj.type == raw.FPDF_PAGEOBJ_TEXT
                            and raw.FPDFTextObj_GetTextRenderMode(obj) in (
                                raw.FPDF_TEXTRENDERMODE_FILL_CLIP, raw.FPDF_TEXTRENDERMODE_STROKE_CLIP,
                                raw.FPDF_TEXTRENDERMODE_FILL_STROKE_CLIP, raw.FPDF_TEXTRENDERMODE_CLIP,
                            )
                            or obj.type != raw.FPDF_PAGEOBJ_IMAGE and raw.FPDFPageObj_HasTransparency(obj)
                            for obj in objects
                        )
                        or len(objects) > 100 and (
                            page.get_rotation() != 0
                            or sum(_complex_object(obj, bbox) for obj in objects) > 20
                        )
                    )
                    if page_fallback:
                        _add_rendered_page(
                            page, slide, left, top, scale, dpi, width, height, annotations=True, opaque=True
                        )
                        continue
                    for object_index, obj in enumerate(objects):
                        if object_index == 0 and _white_page_rectangle(obj, bbox):
                            continue
                        converted = False
                        if page.get_rotation() == 0:
                            if obj.type == raw.FPDF_PAGEOBJ_PATH:
                                converted = _path(obj, slide, bbox, left, top, scale)
                            elif obj.type == raw.FPDF_PAGEOBJ_IMAGE:
                                converted = _image(obj, slide, bbox, left, top, scale, dpi)
                            elif obj.type == raw.FPDF_PAGEOBJ_TEXT:
                                converted = _text(obj, slide, bbox, left, top, scale)
                        elif obj.type == raw.FPDF_PAGEOBJ_TEXT and raw.FPDFTextObj_GetTextRenderMode(obj) == raw.FPDF_TEXTRENDERMODE_INVISIBLE:
                            converted = True
                        if not converted:
                            _render_object(input_path, index, object_index, slide, left, top, scale, dpi, width, height)
                    if raw.FPDFPage_GetAnnotCount(page):
                        _render_object(input_path, index, None, slide, left, top, scale, dpi, width, height)
                finally:
                    textpage.close()
            finally:
                page.close()
        presentation.save(output_path)
