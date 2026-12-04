# pdf2pptx-det

Convert PDF files to PowerPoint presentations with one slide per page.

## Installation

```sh
python -m pip install .
```

Requires Python 3.11 or later. The project uses permissively licensed
pdfplumber, pypdfium2/PDFium, and python-pptx.

## Usage

```sh
pdf2pptx-det input.pdf output.pptx
# The output defaults to input.pptx:
pdf2pptx-det input.pdf
# Increase or decrease graphics resolution (default 150 DPI):
pdf2pptx-det input.pdf output.pptx --dpi 200
```

It can also be used from Python:

```python
from pdf2pptx_det import convert

convert("input.pdf", "output.pptx", dpi=150)
```

All slides use the first page's dimensions. Pages with different dimensions
are scaled proportionally and centered on the slide. PowerPoint's slide-size
limits may require scaling or padding unusually large or small pages. Images and vector
graphics are rendered together as a slide-sized picture, not individual
editable PowerPoint objects. Extractable horizontal, filled text is recreated
as editable text boxes. If a page contains rotated, invisible, outlined, or
clipping text, unsupported colors, form objects, or a rotated page, its text is
instead retained in the picture to avoid changing its appearance. Fonts,
spacing, layering, colors, and complex PDF effects may
not match exactly; embedded PDF fonts are not copied to the presentation.
Scanned PDFs remain images (there is no OCR).
