import ctypes
import math
from io import BytesIO

import pypdfium2 as pdfium
import pypdfium2.raw as raw
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Pt


def _rgba(obj, getter):
    channels = [ctypes.c_uint() for _ in range(4)]
    if not getter(obj, *(ctypes.byref(channel) for channel in channels)):
        return None
    return tuple(channel.value for channel in channels)


def _clipped(obj):
    clip = raw.FPDFPageObj_GetClipPath(obj)
    return bool(clip) and raw.FPDFClipPath_CountPaths(clip) > 0


def _inside(obj, bbox):
    left, bottom, right, top = obj.get_bounds()
    return left >= bbox[0] and bottom >= bbox[1] and right <= bbox[2] and top <= bbox[3]


def _point(x, y, bbox, left, top, scale):
    return left + (x - bbox[0]) * scale, top + (bbox[3] - y) * scale


def _white_page_rectangle(obj, bbox):
    if obj.type != raw.FPDF_PAGEOBJ_PATH or _clipped(obj):
        return False
    fill, stroke = ctypes.c_int(), ctypes.c_int()
    if not raw.FPDFPath_GetDrawMode(obj, ctypes.byref(fill), ctypes.byref(stroke)):
        return False
    if not fill.value or stroke.value or _rgba(obj, raw.FPDFPageObj_GetFillColor) != (255, 255, 255, 255):
        return False
    count = raw.FPDFPath_CountSegments(obj)
    if count not in (4, 5):
        return False
    matrix = obj.get_matrix()
    points = []
    closed = False
    for i in range(count):
        segment = raw.FPDFPath_GetPathSegment(obj, i)
        expected = raw.FPDF_SEGMENT_MOVETO if i == 0 else raw.FPDF_SEGMENT_LINETO
        if raw.FPDFPathSegment_GetType(segment) != expected:
            return False
        x, y = ctypes.c_float(), ctypes.c_float()
        if not raw.FPDFPathSegment_GetPoint(segment, ctypes.byref(x), ctypes.byref(y)):
            return False
        points.append(matrix.on_point(x.value, y.value))
        closed = bool(raw.FPDFPathSegment_GetClose(segment))
    if count == 5 and points[-1] == points[0]:
        points.pop()
        closed = True
    x0, y0 = min(x for x, _ in points), min(y for _, y in points)
    x1, y1 = max(x for x, _ in points), max(y for _, y in points)
    corners = ((x0, y0), (x1, y0), (x1, y1), (x0, y1))
    return (
        closed and len(points) == 4
        and x0 <= bbox[0] + 0.01 and y0 <= bbox[1] + 0.01
        and x1 >= bbox[2] - 0.01 and y1 >= bbox[3] - 0.01
        and all(any(abs(x - cx) < 0.01 and abs(y - cy) < 0.01 for cx, cy in corners) for x, y in points)
        and len(set(points)) == 4
        and all(
            abs(points[i][0] - points[(i + 1) % 4][0]) < 0.01
            or abs(points[i][1] - points[(i + 1) % 4][1]) < 0.01
            for i in range(4)
        )
    )


def _path(obj, slide, bbox, left, top, scale):
    fill, stroke = ctypes.c_int(), ctypes.c_int()
    if not raw.FPDFPath_GetDrawMode(obj, ctypes.byref(fill), ctypes.byref(stroke)):
        return False
    fill_color = _rgba(obj, raw.FPDFPageObj_GetFillColor) if fill.value else None
    line_color = _rgba(obj, raw.FPDFPageObj_GetStrokeColor) if stroke.value else None
    if (fill.value and (fill_color is None or fill_color[3] != 255)) or (
        stroke.value and (line_color is None or line_color[3] != 255)
    ):
        return False
    if raw.FPDFPageObj_GetDashCount(obj) > 0 or _clipped(obj) or not _inside(obj, bbox):
        return False
    matrix = obj.get_matrix()
    if stroke.value and (
        abs(matrix.a * matrix.c + matrix.b * matrix.d) > 0.001
        or abs(math.hypot(matrix.a, matrix.b) - math.hypot(matrix.c, matrix.d)) > 0.001
    ):
        return False

    segments = []
    for i in range(raw.FPDFPath_CountSegments(obj)):
        segment = raw.FPDFPath_GetPathSegment(obj, i)
        x, y = ctypes.c_float(), ctypes.c_float()
        if not raw.FPDFPathSegment_GetPoint(segment, ctypes.byref(x), ctypes.byref(y)):
            return False
        kind = raw.FPDFPathSegment_GetType(segment)
        x, y = matrix.on_point(x.value, y.value)
        segments.append((kind, _point(x, y, bbox, left, top, scale), bool(raw.FPDFPathSegment_GetClose(segment))))
    if not segments or segments[0][0] != raw.FPDF_SEGMENT_MOVETO:
        return False
    if sum(kind == raw.FPDF_SEGMENT_MOVETO for kind, _, _ in segments) > 1:
        return False

    points = [segments[0][1]]
    closed = segments[0][2]
    i = 1
    while i < len(segments):
        kind, point, close = segments[i]
        if kind == raw.FPDF_SEGMENT_LINETO:
            points.append(point)
        elif kind == raw.FPDF_SEGMENT_BEZIERTO and i + 2 < len(segments):
            control1, control2, end = segments[i:i + 3]
            if any(part[0] != raw.FPDF_SEGMENT_BEZIERTO for part in (control1, control2, end)):
                return False
            start = points[-1]
            for step in range(1, 13):
                t = step / 12
                points.append(tuple(
                    (1 - t) ** 3 * start[j] + 3 * (1 - t) ** 2 * t * control1[1][j]
                    + 3 * (1 - t) * t ** 2 * control2[1][j] + t ** 3 * end[1][j]
                    for j in (0, 1)
                ))
            close = end[2]
            i += 2
        else:
            return False
        closed = closed or close
        i += 1
    if len(points) < 2:
        return False

    xs, ys = [point[0] for point in points], [point[1] for point in points]
    rectangle = (
        closed and len(points) in (4, 5)
        and len(set(xs)) == 2 and len(set(ys)) == 2
        and all(points[j][0] == points[(j + 1) % len(points)][0]
                or points[j][1] == points[(j + 1) % len(points)][1] for j in range(len(points)))
    )
    if rectangle:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Pt(min(xs)), Pt(min(ys)), Pt(max(xs) - min(xs)), Pt(max(ys) - min(ys))
        )
    elif len(points) == 2 and not closed and not fill_color:
        shape = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Pt(points[0][0]), Pt(points[0][1]), Pt(points[1][0]), Pt(points[1][1])
        )
    else:
        builder = slide.shapes.build_freeform(Pt(points[0][0]), Pt(points[0][1]))
        builder.add_line_segments([(Pt(x), Pt(y)) for x, y in points[1:]], close=closed)
        shape = builder.convert_to_shape()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(*fill_color[:3])
    elif len(points) != 2 or closed:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = RGBColor(*line_color[:3])
        width = ctypes.c_float()
        if raw.FPDFPageObj_GetStrokeWidth(obj, ctypes.byref(width)):
            shape.line.width = Pt(width.value * math.hypot(matrix.a, matrix.b) * scale)
    else:
        shape.line.fill.background()
    return True


def _image(obj, slide, bbox, left, top, scale, dpi):
    matrix = obj.get_matrix()
    if _clipped(obj) or not _inside(obj, bbox) or abs(matrix.b) > 0.001 or abs(matrix.c) > 0.001:
        return False
    if matrix.a <= 0 or matrix.d <= 0:
        return False
    x0, y0, x1, y1 = obj.get_bounds()
    width, height = x1 - x0, y1 - y0
    if width <= 0 or height <= 0:
        return True
    pixels_x, pixels_y = obj.get_px_size()
    factor = min(max(pixels_x / width, pixels_y / height), dpi / 72, 4096 / max(width, height))
    if min(width, height) * factor < 1:
        return False
    obj.set_matrix(matrix.scale(factor, factor))
    try:
        bitmap = obj.get_bitmap(render=True, scale_to_original=False)
    finally:
        obj.set_matrix(matrix)
    try:
        image = BytesIO()
        bitmap.to_pil().save(image, format="PNG")
        image.seek(0)
        x, y = _point(x0, y1, bbox, left, top, scale)
        slide.shapes.add_picture(image, Pt(x), Pt(y), width=Pt(width * scale), height=Pt(height * scale))
    finally:
        bitmap.warn_on_close = False
        bitmap.close()
    return True


def _add_rendered_page(page, slide, left, top, scale, dpi, width, height, *, annotations, opaque=False):
    bitmap = page.render(
        scale=dpi / 72, fill_color=(255, 255, 255, 255) if opaque else (0, 0, 0, 0),
        draw_annots=annotations,
    )
    try:
        rendered = bitmap.to_pil().convert("RGBA")
        bounds = rendered.getchannel("A").getbbox()
        if bounds:
            image = BytesIO()
            rendered.crop(bounds).save(image, format="PNG")
            image.seek(0)
            x0, y0, x1, y1 = bounds
            xscale, yscale = width / rendered.width * scale, height / rendered.height * scale
            slide.shapes.add_picture(
                image, Pt(left + x0 * xscale), Pt(top + y0 * yscale),
                width=Pt((x1 - x0) * xscale), height=Pt((y1 - y0) * yscale),
            )
    finally:
        bitmap.close()


def _render_object(input_path, index, object_index, slide, left, top, scale, dpi, width, height):
    with pdfium.PdfDocument(input_path) as document:
        page = document[index]
        try:
            objects = list(page.get_objects(max_depth=1))
            for i in range(len(objects) - 1, -1, -1):
                if object_index is None or i != object_index:
                    page.remove_obj(objects[i])
                    objects[i].close()
            _add_rendered_page(
                page, slide, left, top, scale, dpi, width, height, annotations=object_index is None
            )
        finally:
            page.close()
