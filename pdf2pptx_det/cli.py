import argparse
import sys
from pathlib import Path

from .converter import convert


def main(argv=None):
    parser = argparse.ArgumentParser(description="Convert a PDF into PowerPoint slides.")
    parser.add_argument("input", type=Path, help="input PDF file")
    parser.add_argument("output", nargs="?", type=Path, help="output PPTX file (default: input with .pptx extension)")
    parser.add_argument("--dpi", type=int, default=150, help="resolution for rasterized objects (default: 150)")
    args = parser.parse_args(argv)
    try:
        convert(args.input, args.output or args.input.with_suffix(".pptx"), dpi=args.dpi)
    except Exception as exc:
        print(f"pdf2pptx-det: {exc}", file=sys.stderr)
        return 1
    return 0
