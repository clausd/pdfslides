"""Pure conversion logic — no CLI concerns."""

from __future__ import annotations

import io
from pathlib import Path
from typing import Callable, Optional, Sequence

import fitz  # pymupdf
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu

SLIDE_WIDTH_INCHES = 10.0
EMU_PER_INCH = 914400

BUILTIN_RATIOS: dict[str, tuple[float, float]] = {
    "16:9": (16.0, 9.0),
    "4:3": (4.0, 3.0),
    "1:1": (1.0, 1.0),
    "16:10": (16.0, 10.0),
    "A4": (297.0, 210.0),  # landscape A4 (mm proportions)
}


def parse_ratio(ratio: str, first_page: Optional[fitz.Page] = None) -> tuple[float, float]:
    """Return (width_inches, height_inches) for the slide.

    Special value 'match' derives dimensions from the first PDF page so that
    no letterboxing is applied.  All other values fix the width at
    SLIDE_WIDTH_INCHES and derive height from the ratio.
    """
    if ratio == "match":
        if first_page is None:
            raise ValueError("'match' ratio requires a PDF page to be supplied")
        w_pt = first_page.rect.width
        h_pt = first_page.rect.height
        scale = SLIDE_WIDTH_INCHES / (w_pt / 72.0)
        return SLIDE_WIDTH_INCHES, (h_pt / 72.0) * scale

    if ratio in BUILTIN_RATIOS:
        w, h = BUILTIN_RATIOS[ratio]
    else:
        parts = ratio.split(":")
        if len(parts) != 2:
            raise ValueError(
                f"Invalid ratio '{ratio}'. Use a built-in (16:9, 4:3, …) or W:H."
            )
        try:
            w, h = float(parts[0]), float(parts[1])
        except ValueError:
            raise ValueError(f"Invalid ratio '{ratio}'. W and H must be numbers.")

    return SLIDE_WIDTH_INCHES, SLIDE_WIDTH_INCHES * h / w


def parse_color(color: str) -> tuple[int, int, int]:
    """Return an (r, g, b) tuple from 'black', 'white', or '#rrggbb'."""
    color = color.strip().lower()
    named = {"black": (0, 0, 0), "white": (255, 255, 255)}
    if color in named:
        return named[color]
    if color.startswith("#") and len(color) == 7:
        try:
            r = int(color[1:3], 16)
            g = int(color[3:5], 16)
            b = int(color[5:7], 16)
            return r, g, b
        except ValueError:
            pass
    raise ValueError(f"Invalid colour '{color}'. Use 'black', 'white', or '#rrggbb'.")


def convert(
    pdf_paths: Sequence[Path],
    output_path: Path,
    ratio: str = "16:9",
    dpi: int = 150,
    bg_color: str = "white",
    quiet: bool = False,
    on_page: Optional[Callable[[int, int], None]] = None,
) -> int:
    """Convert one or more PDFs to a .pptx file.

    Parameters
    ----------
    pdf_paths:   Ordered list of PDF files; pages are appended in order.
    output_path: Destination .pptx file.
    ratio:       Aspect ratio string or 'match'.
    dpi:         Render resolution for rasterising PDF pages.
    bg_color:    Slide background colour (name or #rrggbb).
    quiet:       Unused — kept for API symmetry with the CLI.
    on_page:     Optional callback(current_page, total_pages) called per page.

    Returns the total number of slides created.
    """
    r, g, b = parse_color(bg_color)

    docs = [fitz.open(str(p)) for p in pdf_paths]
    total_pages = sum(len(d) for d in docs)

    slide_w_in, slide_h_in = parse_ratio(ratio, docs[0][0])
    slide_w_emu = Emu(int(slide_w_in * EMU_PER_INCH))
    slide_h_emu = Emu(int(slide_h_in * EMU_PER_INCH))

    prs = Presentation()
    prs.slide_width = slide_w_emu
    prs.slide_height = slide_h_emu
    blank_layout = prs.slide_layouts[6]

    page_num = 0
    for doc in docs:
        for page in doc:
            page_num += 1
            if on_page:
                on_page(page_num, total_pages)

            # Rasterise
            zoom = dpi / 72.0
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            img_bytes = pix.tobytes("png")

            # Centre-fit: scale to fill slide while preserving page aspect ratio
            page_w_in = page.rect.width / 72.0
            page_h_in = page.rect.height / 72.0
            scale = min(slide_w_in / page_w_in, slide_h_in / page_h_in)
            img_w_in = page_w_in * scale
            img_h_in = page_h_in * scale
            img_x_in = (slide_w_in - img_w_in) / 2.0
            img_y_in = (slide_h_in - img_h_in) / 2.0

            slide = prs.slides.add_slide(blank_layout)

            # Background fill
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(r, g, b)

            # Place image
            slide.shapes.add_picture(
                io.BytesIO(img_bytes),
                Emu(int(img_x_in * EMU_PER_INCH)),
                Emu(int(img_y_in * EMU_PER_INCH)),
                Emu(int(img_w_in * EMU_PER_INCH)),
                Emu(int(img_h_in * EMU_PER_INCH)),
            )

        doc.close()

    prs.save(str(output_path))
    return total_pages
