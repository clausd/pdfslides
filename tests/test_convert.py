"""
Integration test for pdf2slides.

Generates two fixture PDFs on the fly (no external files needed):
  - two_pages.pdf  — pages labelled "1" and "2"
  - one_page.pdf   — single page labelled "3"

Merges them and asserts the output .pptx has exactly 3 slides.
"""

from __future__ import annotations

import io
from pathlib import Path

import fitz
import pytest
from pptx import Presentation

from pdf2slides.converter import convert


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _make_pdf(labels: list[str], width: float = 595, height: float = 842) -> bytes:
    """Return PDF bytes with one page per label, digit centred in large font."""
    doc = fitz.open()
    for label in labels:
        page = doc.new_page(width=width, height=height)
        # Vertical centre rect: a band in the middle third of the page
        rect = fitz.Rect(0, height / 3, width, height * 2 / 3)
        page.insert_textbox(
            rect,
            label,
            fontsize=220,
            align=fitz.TEXT_ALIGN_CENTER,
            color=(0, 0, 0),
        )
    buf = io.BytesIO()
    doc.save(buf)
    doc.close()
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------

@pytest.fixture(scope="module")
def fixture_pdfs(tmp_path_factory) -> tuple[Path, Path]:
    """Write the two test PDFs and return their paths."""
    base = tmp_path_factory.mktemp("pdfs")

    pdf1 = base / "two_pages.pdf"
    pdf1.write_bytes(_make_pdf(["1", "2"]))

    pdf2 = base / "one_page.pdf"
    pdf2.write_bytes(_make_pdf(["3"]))

    return pdf1, pdf2


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------

def test_slide_count(fixture_pdfs, tmp_path):
    pdf1, pdf2 = fixture_pdfs
    output = tmp_path / "merged.pptx"

    total = convert(
        pdf_paths=[pdf1, pdf2],
        output_path=output,
        ratio="16:9",
        dpi=72,       # low DPI — fast enough for a test
        bg_color="white",
    )

    assert total == 3, f"Expected 3 slides, got {total}"
    assert output.exists(), "Output file was not created"

    prs = Presentation(str(output))
    assert len(prs.slides) == 3, f"PPTX has {len(prs.slides)} slides, expected 3"


def test_output_dimensions_16_9(fixture_pdfs, tmp_path):
    """Slide width should be 10 in and height ~5.625 in (16:9)."""
    pdf1, pdf2 = fixture_pdfs
    output = tmp_path / "merged_16_9.pptx"

    convert(pdf_paths=[pdf1, pdf2], output_path=output, ratio="16:9", dpi=72)

    prs = Presentation(str(output))
    emu_per_inch = 914400
    assert abs(prs.slide_width / emu_per_inch - 10.0) < 0.01
    assert abs(prs.slide_height / emu_per_inch - 5.625) < 0.01


def test_background_color(fixture_pdfs, tmp_path):
    """Background fill should honour the --bg option."""
    pdf1, _ = fixture_pdfs
    output = tmp_path / "dark.pptx"

    convert(pdf_paths=[pdf1], output_path=output, ratio="16:9", dpi=72, bg_color="black")

    prs = Presentation(str(output))
    fill = prs.slides[0].background.fill
    rgb = fill.fore_color.rgb
    assert str(rgb) == "000000", f"Expected black background, got #{rgb}"


def test_ratio_4_3(fixture_pdfs, tmp_path):
    pdf1, _ = fixture_pdfs
    output = tmp_path / "ratio_4_3.pptx"

    convert(pdf_paths=[pdf1], output_path=output, ratio="4:3", dpi=72)

    prs = Presentation(str(output))
    emu_per_inch = 914400
    assert abs(prs.slide_width / emu_per_inch - 10.0) < 0.01
    assert abs(prs.slide_height / emu_per_inch - 7.5) < 0.01
