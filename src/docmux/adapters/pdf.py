from __future__ import annotations

import hashlib
import io
from importlib.metadata import version as package_version
from pathlib import Path
from typing import Any

import pdfplumber
from pypdf import PdfReader

from docmux.adapters.base import ReadOptions
from docmux.errors import CorruptDocument, DependencyMissing, DocmuxError
from docmux.losses import make_loss
from docmux.model import Document, Loss, Manifest
from docmux.ranges import filter_indices
from docmux.transforms import ocr as ocr_transform
from docmux.transforms.assets import AssetSink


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


def _is_full_page_image(meta: Any, page_width: float, page_height: float) -> bool:
    try:
        area = (float(meta["x1"]) - float(meta["x0"])) * (
            float(meta["bottom"]) - float(meta["top"])
        )
    except (KeyError, TypeError, ValueError):
        return False
    page_area = page_width * page_height
    return page_area > 0 and area >= 0.8 * page_area


def _render_ocr(page: Any, lang: str) -> str | None:
    if not ocr_transform.is_available():
        return None
    try:
        image = page.to_image(resolution=300).original
        text = ocr_transform.image_to_text(image, lang)
    except Exception:
        return None
    return str(text).strip() or None


def _extract_page_images(reader_page: Any, sink: AssetSink, seen: set[str]) -> list[str]:
    refs: list[str] = []
    try:
        images = list(reader_page.images)
    except Exception:
        return refs
    for item in images:
        try:
            data = item.data
            pil = item.image
            pil.load()
        except Exception:
            continue
        digest = hashlib.sha256(data).hexdigest()
        if digest in seen:
            continue
        name = getattr(item, "name", "") or ""
        fmt = (getattr(pil, "format", "") or "").upper()
        try:
            if fmt in {"JPEG", "JPG"}:
                ref = sink.add_bytes(data, ".jpg", "image/jpeg", original=name or None)
            else:
                if pil.mode not in {"RGB", "RGBA", "L", "P"}:
                    pil = pil.convert("RGB")
                buffer = io.BytesIO()
                pil.save(buffer, format="PNG")
                ref = sink.add_bytes(buffer.getvalue(), ".png", "image/png", original=name or None)
        except Exception:
            continue
        if ref:
            seen.add(digest)
            refs.append(ref)
    return refs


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
        try:
            reader = PdfReader(str(path))
        except Exception as exc:
            pdf.close()
            raise CorruptDocument(f"cannot open pdf: {exc}") from None

        losses: list[Loss] = []
        warnings: list[str] = []
        parts: list[str] = []
        pages_with_text = 0
        pages_ocr = 0
        skipped_images = 0
        table_errors = 0
        sink = AssetSink(options.assets_dir, options.assets_name)
        seen_hashes: set[str] = set()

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
            if options.ocr == "on" and not ocr_transform.is_available():
                raise DependencyMissing(
                    "OCR is not available",
                    hint=(
                        'install OCR support: pip install "docmux[ocr]" '
                        "and tesseract with language data"
                    ),
                )

            for index in indices:
                page = pdf.pages[index - 1]
                try:
                    text = page.extract_text() or ""
                except Exception as exc:
                    text = ""
                    warnings.append(f"page {index}: text extraction failed: {exc}")
                used_ocr = False
                if not text.strip() and options.ocr != "off":
                    ocr_text = _render_ocr(page, options.ocr_lang)
                    if ocr_text:
                        text = ocr_text
                        used_ocr = True
                        pages_ocr += 1
                image_meta = list(getattr(page, "images", None) or [])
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
                if not used_ocr:
                    full_page = len(image_meta) == 1 and _is_full_page_image(
                        image_meta[0], float(page.width), float(page.height)
                    )
                    if options.images and text.strip() and not full_page:
                        try:
                            page_refs = _extract_page_images(
                                reader.pages[index - 1], sink, seen_hashes
                            )
                            blocks.extend(f"![]({ref})" for ref in page_refs)
                        except Exception as exc:
                            warnings.append(f"page {index}: image extraction failed: {exc}")
                    elif image_meta:
                        skipped_images += len(image_meta)
                if blocks:
                    parts.append("\n\n".join(blocks))

        if pages_with_text == 0:
            hint = "install OCR support with the ocr extra and tesseract, then retry"
            if options.ocr == "off":
                hint = "OCR is disabled by --ocr off"
            raise CorruptDocument("pdf has no text layer", hint=hint)

        if pages_ocr:
            losses.append(
                make_loss(
                    "pdf.ocr",
                    count=pages_ocr,
                    message="text is obtained via OCR; verify it manually",
                )
            )
        if skipped_images:
            losses.append(
                make_loss(
                    "images.skipped",
                    count=skipped_images,
                    message="images were not extracted",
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
            "pages_ocr": pages_ocr,
            "slides": None,
            "sheets": None,
        }
        output_meta = {"assets_renamed": sink.renamed} if sink.renamed else {}
        manifest = Manifest(
            source={},
            adapter={"name": self.name, "version": self.version, "quality": self.quality},
            output=output_meta,
            coverage=coverage,
            stats={},
            losses=losses,
            warnings=warnings,
        )
        return Document(md=md, assets=sink.assets, manifest=manifest, path=path)
