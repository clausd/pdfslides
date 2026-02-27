# pdf2slides

Convert one or more PDF files into a PowerPoint presentation (.pptx), with each page
becoming a slide. Supports configurable aspect ratios with automatic letterboxing,
custom DPI, and background colour.

## Install

```bash
pip install pdf2slides
```

Or run without installing via [uv](https://github.com/astral-sh/uv):

```bash
uv run --with pdf2slides pdf2slides my.pdf
```

## Usage

```
pdf2slides [OPTIONS] PDF [PDF...]
```

### Examples

```bash
# Basic: 16:9 slides at 150 DPI, white background
pdf2slides presentation.pdf

# Custom output path + open when done
pdf2slides presentation.pdf -o slides.pptx --open

# 4:3 with dark background, combine two PDFs
pdf2slides -r 4:3 -b "#1a1a2e" part1.pdf part2.pdf -o combined.pptx

# Match slide size to the PDF's own page size (no letterboxing)
pdf2slides -r match report.pdf

# High-quality render
pdf2slides -d 300 presentation.pdf
```

## Options

| Option | Default | Description |
|--------|---------|-------------|
| `-o, --output PATH` | `<first PDF>.pptx` | Output file path |
| `-r, --ratio RATIO` | `16:9` | Aspect ratio (see below) |
| `-d, --dpi INT` | `150` | Render resolution |
| `-b, --bg COLOUR` | `white` | Background: `black`, `white`, or `#rrggbb` |
| `--open` | off | Open the file after creation |
| `-q, --quiet` | off | Suppress all output |
| `-V, --version` | | Show version and exit |
| `-h, --help` | | Show help and exit |

### Aspect Ratios

| Value | Slide size |
|-------|-----------|
| `16:9` | 10 × 5.625 inches (widescreen, default) |
| `4:3` | 10 × 7.5 inches (standard) |
| `1:1` | 10 × 10 inches (square) |
| `16:10` | 10 × 6.25 inches (widescreen laptop) |
| `A4` | 10 × 7.07 inches (landscape A4) |
| `match` | Derived from first PDF page — no letterboxing |
| `W:H` | Any custom ratio, e.g. `21:9` |

When the PDF page aspect ratio differs from the slide ratio, the page is scaled to fit
and centred; remaining space is filled with the background colour (letterboxing).

## Tips

- Combine multiple PDFs in one command; pages are appended in order.
- Use `--dpi 300` for crisp slides intended for printing.
- Use `-b black` with dark-themed PDFs to avoid white bars.
- `uv run --with .` runs from the local source tree without `pip install`.

## Development

```bash
git clone <repo>
cd pdf2slides
uv sync
uv run pdf2slides --help
```

## License

MIT
