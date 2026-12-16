from __future__ import annotations

import re
import zipfile
from collections.abc import Iterator
from importlib.metadata import version as package_version
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from docmux.adapters.base import ReadOptions
from docmux.errors import CorruptDocument, DocmuxError
from docmux.locators import compose_segments
from docmux.losses import make_loss
from docmux.model import Document, Loss, Manifest
from docmux.ranges import filter_indices
from docmux.transforms.assets import AssetSink

CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean_text(text: str) -> str:
    return CONTROL_RE.sub(" ", text)


def _escape_cell(value: Any) -> str:
    text = "" if value is None else str(value)
    return " ".join(text.replace("|", "\\|").split())


def _table_markdown(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    padded = [row + [""] * (width - len(row)) for row in rows]
    lines = ["| " + " | ".join(padded[0]) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    lines.extend("| " + " | ".join(row) + " |" for row in padded[1:])
    return "\n".join(lines)


def _iter_shapes(shapes: Any, groups: list[int]) -> Iterator[Any]:
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            groups[0] += 1
            yield from _iter_shapes(shape.shapes, groups)
        else:
            yield shape


def _chart_markdown(chart: Any) -> str | None:
    try:
        plot = chart.plots[0]
        series = list(plot.series)
        categories = [str(item) for item in plot.categories]
        names = [
            getattr(item, "name", "") or f"Series {index + 1}" for index, item in enumerate(series)
        ]
        rows = [["", *names]]
        for index, category in enumerate(categories):
            row = [category]
            for item in series:
                values = list(item.values)
                value = values[index] if index < len(values) else None
                row.append("" if value is None else str(value))
            rows.append(row)
        escaped = [[_escape_cell(cell) for cell in row] for row in rows]
        return _table_markdown(escaped)
    except Exception:
        return None


class PptxAdapter:
    name = "pptx"
    formats = frozenset({"pptx"})
    quality = 0

    def __init__(self) -> None:
        self.version = package_version("python-pptx")

    def can_read(self, path: Path) -> bool:
        return True

    def read(self, path: Path, options: ReadOptions) -> Document:
        try:
            presentation = Presentation(str(path))
        except Exception as exc:
            raise CorruptDocument(f"cannot open pptx: {exc}") from None

        slides = list(presentation.slides)
        total = len(slides)
        indices = filter_indices(options.slides, total)
        if not indices:
            raise DocmuxError(
                "no slides selected",
                hint="check the --slides range",
            )

        sink = AssetSink(options.assets_dir, options.assets_name)
        losses: list[Loss] = []
        warnings: list[str] = []
        groups = [0]
        charts = 0
        disabled_images = 0
        segments: list[tuple[str, int, str | None, str]] = []

        for index in indices:
            slide = slides[index - 1]
            title_shape = slide.shapes.title
            title_text = ""
            if title_shape is not None and title_shape.has_text_frame:
                title_text = " ".join(_clean_text(title_shape.text).split())
            heading = f"## {title_text or f'Слайд {index}'}"
            title_id = title_shape.shape_id if title_shape is not None else None

            body: list[str] = []
            for shape in _iter_shapes(slide.shapes, groups):
                if title_id is not None and shape.shape_id == title_id:
                    continue
                if getattr(shape, "has_table", False):
                    rows = [
                        [_escape_cell(cell.text) for cell in row.cells] for row in shape.table.rows
                    ]
                    if rows:
                        body.append(_table_markdown(rows))
                    continue
                if getattr(shape, "has_chart", False):
                    charts += 1
                    chart_md = _chart_markdown(shape.chart)
                    if chart_md:
                        body.append(chart_md)
                    continue
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    if options.images == "none":
                        disabled_images += 1
                        continue
                    ref = sink.add_bytes(
                        shape.image.blob,
                        "." + shape.image.ext,
                        shape.image.content_type or "application/octet-stream",
                        original=getattr(shape, "name", None),
                    )
                    if ref:
                        body.append(f"![]({ref})")
                    continue
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        text = _clean_text(paragraph.text).strip()
                        if text:
                            body.append(text)

            if not body:
                continue

            slide_parts = [heading, *body]
            if slide.has_notes_slide:
                notes = _clean_text(slide.notes_slide.notes_text_frame.text).strip()
                if notes:
                    slide_parts.append("> Заметки: " + " ".join(notes.split()))
            segments.append(("slide", index, None, "\n\n".join(slide_parts)))

        md, locators = compose_segments(segments)

        if groups[0]:
            losses.append(
                make_loss(
                    "pptx.grouped",
                    count=groups[0],
                    message="grouped shapes are flattened",
                )
            )
        if disabled_images:
            losses.append(
                make_loss(
                    "images.disabled",
                    count=disabled_images,
                    message="image extraction is disabled",
                )
            )
        if charts:
            losses.append(
                make_loss(
                    "pptx.chart",
                    count=charts,
                    message="chart data is converted to a table",
                )
            )
        try:
            with zipfile.ZipFile(path) as archive:
                diagrams = [name for name in archive.namelist() if name.startswith("ppt/diagrams/")]
        except (zipfile.BadZipFile, OSError):
            diagrams = []
        if diagrams:
            losses.append(
                make_loss(
                    "pptx.smartart",
                    message="SmartArt diagrams are not converted",
                )
            )

        output_meta = {"assets_renamed": sink.renamed} if sink.renamed else {}
        coverage = {
            "pages": None,
            "pages_with_text": None,
            "slides": total,
            "slides_read": len(indices),
            "sheets": None,
        }
        manifest = Manifest(
            source={},
            adapter={"name": self.name, "version": self.version, "quality": self.quality},
            output=output_meta,
            coverage=coverage,
            stats={},
            losses=losses,
            warnings=warnings,
        )
        return Document(md=md, assets=sink.assets, manifest=manifest, path=path, locators=locators)
