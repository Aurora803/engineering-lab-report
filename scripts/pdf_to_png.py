"""Rasterize a PDF to page-<n>.png files through PyMuPDF when Poppler is absent."""

import sys
from pathlib import Path


def main(argv):
    if len(argv) < 3:
        print("usage: pdf_to_png.py <pdf> <output-dir> [dpi]", file=sys.stderr)
        return 2
    try:
        import fitz
    except ImportError:
        print(
            "PyMuPDF is not installed. Install Poppler and pass -PdfToPpm, "
            "or run: python -m pip install pymupdf",
            file=sys.stderr,
        )
        return 3
    pdf = Path(argv[1]).resolve()
    out = Path(argv[2])
    dpi = int(argv[3]) if len(argv) > 3 else 160
    out.mkdir(parents=True, exist_ok=True)
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)
    with fitz.open(pdf) as document:
        for index, page in enumerate(document, start=1):
            page.get_pixmap(matrix=matrix).save(str(out / f"page-{index}.png"))
        print(document.page_count)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
