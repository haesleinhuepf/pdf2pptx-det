# pdf2pptx-det

Convert PDF files to PowerPoint presentations with one slide per page.

## Installation

```sh
python -m pip install .
```

Requires Python 3.11 or later. The project uses permissively licensed
pypdfium2/PDFium and python-pptx.

## Usage

```sh
pdf2pptx-det input.pdf output.pptx
# The output defaults to input.pptx:
pdf2pptx-det input.pdf
# Increase or decrease the resolution for rasterized objects (default 150 DPI):
pdf2pptx-det input.pdf output.pptx --dpi 200
```

It can also be used from Python:

```python
from pdf2pptx_det import convert

convert("input.pdf", "output.pptx", dpi=150)
```

All slides use the first page's dimensions. Pages with different dimensions
are scaled proportionally and centered on the slide. PowerPoint's slide-size
limits may require scaling or padding unusually large or small pages. Lines,
rectangles and other paths are converted to editable PowerPoint shapes,
and images are placed as individual pictures. Extractable horizontal text is
recreated as editable text boxes in PDF paint order.
The slide background is inherited from its layout; a white, un-stroked
rectangle covering the page is omitted when it is the first PDF object.
Other white shapes remain part of the slide.

Complex objects, such as clipped or rotated text, dashed or clipped paths,
form objects and objects on rotated pages, are rendered individually as
transparent pictures rather than flattening the whole page. Pages requiring
text clipping, detected transparency or blending on vector/text/form objects,
and pages with many complex objects fall back to a single rendered picture
to preserve their appearance and avoid excessive processing. Curves are
approximated by line segments. Some PDF effects, including image blending,
may not reproduce exactly. Fonts, spacing, and colors may also differ;
embedded PDF fonts are not copied to the presentation. Scanned PDFs remain
images (there is no OCR).
