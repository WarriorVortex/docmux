from __future__ import annotations

from importlib.metadata import version as package_version
from pathlib import Path
from typing import Any

import pdfplumber

from docmux.adapters.base import ReadOptions
from docmux.errors import CorruptDocument, DocmuxError
from docmux.losses import make_loss
from docmux.model import Document, Loss, Manifest
from docmux.ranges import filter_indices


def _escape_cell(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split()).replace("|", "\\|")


def _table_markdown(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    padded = [row + [""] * (width - len(row)) for row in rows]
    lines = ["| " + " | ".join(padded[0]) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    lines.extend("| " + " | ".join(row) + " |" for row in padded[1:])
    return "\n".join(lines)


def _join_lines(lines: list[str]) -> str:
    text = ""
    for line in lines:
        if not text:
            text = line
        elif text.endswith("-") and line[:1].islower():
            text = text[:-1] + line
        else:
            text += " " + line
    return text


def _lines_to_paragraphs(text: str) -> list[str]:
    paragraphs: list[str] = []
    buffer: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            if buffer:
                paragraphs.append(_join_lines(buffer))
                buffer = []
            continue
        buffer.append(line)
    if buffer:
        paragraphs.append(_join_lines(buffer))
    return [paragraph for paragraph in paragraphs if paragraph]


class PdfAdapter:
    name = "pdfplumber"
    formats = frozenset({"pdf"})
    quality = 0

    def __init__(self) -> None:
        self.version = package_version("pdfplumber")

    def can_read(self, path: Path) -> bool:
        return True

    def read(self, path: Path, options: ReadOptions) -> Document:
        try:
            pdf = pdfplumber.open(str(path))
        except Exception as exc:
            raise CorruptDocument(f"cannot open pdf: {exc}") from None

        losses: list[Loss] = []
        warnings: list[str] = []
        parts: list[str] = []
        pages_with_text = 0
        images_seen = 0
        table_errors = 0

        with pdf:
            total = len(pdf.pages)
            if total == 0:
                raise CorruptDocument("pdf has no pages")
            indices = filter_indices(options.pages, total)
            if not indices:
                raise DocmuxError("no pages selected", hint="check the --pages range")
            if len(indices) > options.max_pages:
                warnings.append(f"only first {options.max_pages} selected pages are read")
                indices = indices[: options.max_pages]

            for index in indices:
                page = pdf.pages[index - 1]
                try:
                    text = page.extract_text() or ""
                except Exception as exc:
                    text = ""
                    warnings.append(f"page {index}: text extraction failed: {exc}")
                images_seen += len(getattr(page, "images", None) or [])
                if text.strip():
                    pages_with_text += 1
                blocks = _lines_to_paragraphs(text)
                try:
                    tables = page.extract_tables() or []
                except Exception:
                    tables = []
                    table_errors += 1
                for table in tables:
                    rows = [[_escape_cell(cell) for cell in row] for row in table if row]
                    rendered = _table_markdown(rows)
                    if rendered:
                        blocks.append(rendered)
                if blocks:
                    parts.append("\n\n".join(blocks))

        if pages_with_text == 0:
            raise CorruptDocument(
                "pdf has no text layer",
                hint="OCR is not supported; convert the document to text first",
            )

        if images_seen:
            losses.append(
                make_loss(
                    "images.skipped",
                    count=images_seen,
                    message="pdf images are not extracted in this version",
                )
            )
        if table_errors:
            losses.append(
                make_loss(
                    "pdf.tables",
                    count=table_errors,
                    message="table extraction failed on some pages",
                )
            )

        md = "\n\n".join(parts).strip("\n") + "\n"
        coverage = {
            "pages": total,
            "pages_with_text": pages_with_text,
            "slides": None,
            "sheets": None,
        }
        manifest = Manifest(
            source={},
            adapter={"name": self.name, "version": self.version, "quality": self.quality},
            output={},
            coverage=coverage,
            stats={},
            losses=losses,
            warnings=warnings,
        )
        return Document(md=md, assets=[], manifest=manifest, path=path)
