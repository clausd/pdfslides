"""Click CLI entry point for pdf2slides."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import click
from rich.progress import (
    BarColumn,
    Progress,
    SpinnerColumn,
    TextColumn,
    TimeElapsedColumn,
)

from pdf2slides import __version__
from pdf2slides.converter import convert


@click.command(context_settings={"help_option_names": ["-h", "--help"]})
@click.argument(
    "pdfs",
    nargs=-1,
    required=True,
    type=click.Path(exists=True, path_type=Path),
)
@click.option(
    "-o", "--output",
    type=click.Path(path_type=Path),
    default=None,
    help="Output .pptx path  [default: <first PDF>.pptx]",
)
@click.option(
    "-r", "--ratio",
    default="16:9",
    show_default=True,
    help="Aspect ratio: 16:9 | 4:3 | 1:1 | 16:10 | A4 | match | W:H",
)
@click.option(
    "-d", "--dpi",
    default=150,
    show_default=True,
    type=int,
    help="Render resolution",
)
@click.option(
    "-b", "--bg", "bg_color",
    default="white",
    show_default=True,
    help="Background colour: black | white | #rrggbb",
)
@click.option(
    "--open", "open_after",
    is_flag=True,
    default=False,
    help="Open the file after creation",
)
@click.option(
    "-q", "--quiet",
    is_flag=True,
    default=False,
    help="Suppress all output",
)
@click.version_option(__version__, "-V", "--version")
def main(
    pdfs: tuple[Path, ...],
    output: Path | None,
    ratio: str,
    dpi: int,
    bg_color: str,
    open_after: bool,
    quiet: bool,
) -> None:
    """Convert PDF(s) to a PowerPoint presentation.

    Pages from multiple PDFs are appended in order.
    """
    if output is None:
        output = pdfs[0].with_suffix(".pptx")

    if not quiet:
        click.echo(f"pdf2slides v{__version__}")
        click.echo(f"Input:  {', '.join(str(p) for p in pdfs)}")
        click.echo(f"Output: {output}")
        click.echo(f"Ratio:  {ratio}  |  DPI: {dpi}  |  BG: {bg_color}")

    if quiet:
        convert(
            pdf_paths=list(pdfs),
            output_path=output,
            ratio=ratio,
            dpi=dpi,
            bg_color=bg_color,
            quiet=True,
        )
    else:
        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TextColumn("[progress.percentage]{task.percentage:>3.0f}%"),
            TimeElapsedColumn(),
        ) as progress:
            task = progress.add_task("Rendering…", total=None)

            def on_page(current: int, total: int) -> None:
                progress.update(
                    task,
                    completed=current,
                    total=total,
                    description=f"Page {current}/{total}",
                )

            total = convert(
                pdf_paths=list(pdfs),
                output_path=output,
                ratio=ratio,
                dpi=dpi,
                bg_color=bg_color,
                on_page=on_page,
            )

        click.echo(f"Done! {total} slide(s) saved to {output}")

    if open_after:
        _open_file(output)


def _open_file(path: Path) -> None:
    """Open a file with the OS default application."""
    if sys.platform == "darwin":
        subprocess.run(["open", str(path)], check=False)
    elif sys.platform == "win32":
        subprocess.run(["start", str(path)], shell=True, check=False)
    else:
        subprocess.run(["xdg-open", str(path)], check=False)
