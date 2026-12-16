from __future__ import annotations

import hashlib
import io
from collections import Counter
from importlib.metadata import version as package_version
from pathlib import Path
from typing import Any

import pdfplumber
from pypdf import PdfReader

from docmux.adapters.base import ReadOptions
from docmux.errors import CorruptDocument, DependencyMissing, DocmuxError
from docmux.locators import compose_segments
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
        elif text.endswith("-"):
            text = text + line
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


def _group_line_items(lines: list[dict[str, Any]]) -> list[str]:
    if not lines:
        return []
    ordered = sorted(lines, key=lambda item: float(item.get("top", 0.0)))
    heights = sorted(
        max(float(line.get("bottom", 0.0)) - float(line.get("top", 0.0)), 1.0) for line in ordered
    )
    median = heights[len(heights) // 2]
    paragraphs: list[str] = []
    buffer: list[str] = []
    last_bottom: float | None = None
    for line in ordered:
        text = str(line.get("text", "")).strip()
        if not text:
            continue
        top = float(line.get("top", 0.0))
        bottom = float(line.get("bottom", 0.0))
        height = max(bottom - top, 1.0)
        if buffer and last_bottom is not None:
            gap = top - last_bottom
            if gap > max(median * 0.8, height * 0.8):
                paragraphs.append(_join_lines(buffer))
                buffer = []
        buffer.append(text)
        last_bottom = bottom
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


def _full_page_digest(reader_page: Any, meta: Any) -> str | None:
    target = str(meta.get("name") or "").split(".")[0]
    try:
        images = list(reader_page.images)
    except Exception:
        return None
    candidates = [
        item for item in images if Path(str(getattr(item, "name", "") or "")).stem == target
    ]
    if not candidates:
        candidates = images
    for item in candidates:
        try:
            return hashlib.sha256(bytes(item.data)).hexdigest()
        except Exception:
            continue
    return None


def _background_image_hashes(pdf: Any, reader: PdfReader, indices: list[int]) -> set[str]:
    counts: Counter[str] = Counter()
    for index in indices:
        page = pdf.pages[index - 1]
        metas = list(getattr(page, "images", None) or [])
        if len(metas) != 1:
            continue
        if not _is_full_page_image(metas[0], float(page.width), float(page.height)):
            continue
        digest = _full_page_digest(reader.pages[index - 1], metas[0])
        if digest is not None:
            counts[digest] += 1
    return {digest for digest, count in counts.items() if count >= 2}


def _inside_table(line: Any, boxes: list[tuple[float, float, float, float]]) -> bool:
    try:
        top = float(line["top"])
        bottom = float(line["bottom"])
        x0 = float(line.get("x0", 0.0))
        x1 = float(line.get("x1", 0.0))
    except (KeyError, TypeError, ValueError):
        return False
    middle = (top + bottom) / 2.0
    for box_left, box_top, box_right, box_bottom in boxes:
        if (
            box_top - 1.0 <= middle <= box_bottom + 1.0
            and x1 >= box_left - 1.0
            and x0 <= box_right + 1.0
        ):
            return True
    return False


def _render_ocr(page: Any, lang: str) -> str | None:
    if not ocr_transform.is_available():
        return None
    try:
        image = page.to_image(resolution=300).original
        text = ocr_transform.image_to_text(image, lang)
    except Exception:
        return None
    return str(text).strip() or None


def _extract_page_images(
    reader_page: Any, sink: AssetSink, seen: set[str]
) -> list[tuple[str, str]]:
    results: list[tuple[str, str]] = []
    try:
        images = list(reader_page.images)
    except Exception:
        return results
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
        stem = Path(name).stem if name else ""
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
            results.append((stem, ref))
    return results


def _position_images(
    pairs: list[tuple[str, str]],
    metas: list[Any],
    fallback_top: float,
) -> list[tuple[float, str]]:
    ordered_metas = sorted(
        (meta for meta in metas if isinstance(meta, dict)),
        key=lambda meta: float(meta.get("top", 0.0)),
    )
    by_name: dict[str, dict[str, Any]] = {}
    for meta in ordered_metas:
        name = str(meta.get("name") or "").split(".")[0]
        if name:
            by_name.setdefault(name, meta)
    used: set[int] = set()
    positioned: list[tuple[float, str]] = []
    for stem, ref in pairs:
        candidate: dict[str, Any] | None = by_name.get(stem)
        if candidate is None or id(candidate) in used:
            remaining = [item for item in ordered_metas if id(item) not in used]
            candidate = remaining[0] if remaining else None
        if candidate is not None:
            used.add(id(candidate))
            top = float(candidate.get("top", fallback_top))
        else:
            top = fallback_top
        positioned.append((top, ref))
    return positioned


def _assemble_page_blocks(items: list[tuple[float, int, str, Any]]) -> list[str]:
    blocks: list[str] = []
    buffer: list[dict[str, Any]] = []
    for _, _, kind, payload in items:
        if kind == "line":
            buffer.append(payload)
            continue
        if buffer:
            blocks.extend(_group_line_items(buffer))
            buffer = []
        if kind == "image":
            blocks.append(f"![]({payload})")
        else:
            blocks.append(str(payload))
    if buffer:
        blocks.extend(_group_line_items(buffer))
    return blocks


def _clean_table(rows: list[list[Any]]) -> list[list[str]] | None:
    normalized = [[" ".join(_escape_cell(cell).split()) for cell in row] for row in rows]
    normalized = [row for row in normalized if any(cell for cell in row)]
    if len(normalized) < 2:
        return None
    width = max(len(row) for row in normalized)
    padded = [row + [""] * (width - len(row)) for row in normalized]
    keep_columns = [column for column in range(width) if any(row[column] for row in padded)]
    if len(keep_columns) < 2:
        return None
    cleaned = [[row[column] for column in keep_columns] for row in padded]
    non_empty = sum(1 for row in cleaned for cell in row if cell)
    if non_empty < 3:
        return None
    return cleaned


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
        segments: list[tuple[str, int, str | None, str]] = []
        pages_with_text = 0
        pages_ocr = 0
        disabled_images = 0
        background_images = 0
        table_errors = 0
        image_mode = options.images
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
            background_hashes = (
                _background_image_hashes(pdf, reader, indices) if image_mode == "hybrid" else set()
            )

            for index in indices:
                page = pdf.pages[index - 1]
                native_lines: list[dict[str, Any]] = []
                try:
                    if hasattr(page, "extract_text_lines"):
                        native_lines = list(page.extract_text_lines() or [])
                    else:
                        text = page.extract_text() or ""
                        native_lines = [
                            {
                                "text": line,
                                "top": float(position * 20),
                                "bottom": float(position * 20 + 12),
                            }
                            for position, line in enumerate(text.splitlines())
                            if line.strip()
                        ]
                except Exception as exc:
                    native_lines = []
                    warnings.append(f"page {index}: text extraction failed: {exc}")

                used_ocr = False
                ocr_text = ""
                if not native_lines and options.ocr != "off":
                    rendered = _render_ocr(page, options.ocr_lang)
                    if rendered:
                        ocr_text = rendered
                        used_ocr = True
                        pages_ocr += 1

                has_text = used_ocr or bool(native_lines)
                if has_text:
                    pages_with_text += 1

                image_meta = list(getattr(page, "images", None) or [])
                background_skip = False
                if image_meta and image_mode == "none":
                    disabled_images += len(image_meta)
                elif (
                    image_meta
                    and image_mode == "hybrid"
                    and len(image_meta) == 1
                    and _is_full_page_image(image_meta[0], float(page.width), float(page.height))
                ):
                    digest = _full_page_digest(reader.pages[index - 1], image_meta[0])
                    if digest is not None and digest in background_hashes:
                        background_skip = True
                        background_images += len(image_meta)

                if used_ocr:
                    blocks = _lines_to_paragraphs(ocr_text)
                    if image_meta and image_mode != "none" and not background_skip:
                        try:
                            pairs = _extract_page_images(reader.pages[index - 1], sink, seen_hashes)
                            positioned = _position_images(pairs, image_meta, float(page.height))
                            blocks.extend(f"![]({ref})" for _, ref in positioned)
                        except Exception as exc:
                            warnings.append(f"page {index}: image extraction failed: {exc}")
                    if blocks:
                        segments.append(("page", index, None, "\n\n".join(blocks)))
                    continue

                table_boxes: list[tuple[float, float, float, float]] = []
                table_items: list[tuple[float, int, str, str]] = []
                try:
                    found_tables = page.find_tables() or []
                except Exception:
                    found_tables = []
                    table_errors += 1
                for table_object in found_tables:
                    try:
                        rows = table_object.extract() or []
                    except Exception:
                        table_errors += 1
                        continue
                    cleaned = _clean_table(rows)
                    if cleaned is None:
                        continue
                    bbox = getattr(table_object, "bbox", None)
                    top = float(page.height)
                    if bbox is not None and len(bbox) >= 4:
                        table_boxes.append(
                            (
                                float(bbox[0]),
                                float(bbox[1]),
                                float(bbox[2]),
                                float(bbox[3]),
                            )
                        )
                        top = float(bbox[1])
                    rendered = _table_markdown(cleaned)
                    if rendered:
                        table_items.append((top, len(table_items), "table", rendered))

                visible_lines = [
                    line for line in native_lines if not _inside_table(line, table_boxes)
                ]

                image_items: list[tuple[float, int, str, str]] = []
                if image_meta and image_mode != "none" and not background_skip:
                    try:
                        pairs = _extract_page_images(reader.pages[index - 1], sink, seen_hashes)
                        positioned = _position_images(pairs, image_meta, float(page.height))
                        image_items = [
                            (top, order, "image", ref)
                            for order, (top, ref) in enumerate(positioned)
                        ]
                    except Exception as exc:
                        warnings.append(f"page {index}: image extraction failed: {exc}")

                items: list[tuple[float, int, str, Any]] = []
                for order, table_item in enumerate(table_items):
                    items.append((table_item[0], order, "table", table_item[3]))
                for order, line in enumerate(visible_lines):
                    items.append((float(line.get("top", 0.0)), order, "line", line))
                for top, order, kind, ref in image_items:
                    items.append((top, 1000 + order, kind, ref))
                items.sort(key=lambda item: (item[0], item[1]))

                page_blocks = _assemble_page_blocks(items)
                if page_blocks:
                    segments.append(("page", index, None, "\n\n".join(page_blocks)))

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
        if disabled_images:
            losses.append(
                make_loss(
                    "images.disabled",
                    count=disabled_images,
                    message="image extraction is disabled",
                )
            )
        if background_images:
            losses.append(
                make_loss(
                    "images.background",
                    count=background_images,
                    message="background images were skipped",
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

        md, locators = compose_segments(segments)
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
        return Document(md=md, assets=sink.assets, manifest=manifest, path=path, locators=locators)
