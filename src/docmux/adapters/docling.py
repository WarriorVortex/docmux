from __future__ import annotations

import base64
import re
from importlib.metadata import PackageNotFoundError
from importlib.metadata import version as package_version
from pathlib import Path

from docmux.adapters.base import ReadOptions
from docmux.errors import DependencyMissing, DocmuxError
from docmux.model import Document, Loss, Manifest
from docmux.transforms.assets import AssetSink

DATA_URI_RE = re.compile(
    r"!\[(?P<alt>[^\]]*)\]\(data:image/(?P<ext>png|jpe?g|gif);base64,(?P<data>[^)]+)\)"
)


def _extract_data_uri_images(md: str, sink: AssetSink) -> str:
    def replace(match: re.Match[str]) -> str:
        ext = match.group("ext").lower()
        if ext == "jpg":
            ext = "jpeg"
        try:
            data = base64.b64decode(match.group("data"))
        except Exception:
            return ""
        ref = sink.add_bytes(data, f".{ext}", f"image/{ext}")
        if not ref:
            return ""
        alt = match.group("alt")
        caption = "" if alt.lower() in {"image", "img"} else alt
        return f"![{caption}]({ref})"

    return DATA_URI_RE.sub(replace, md)


class DoclingAdapter:
    name = "docling"
    formats = frozenset({"pdf"})
    quality = 1

    def __init__(self) -> None:
        try:
            self.version = package_version("docling")
        except PackageNotFoundError:
            self.version = "unavailable"

    def can_read(self, path: Path) -> bool:
        return True

    def read(self, path: Path, options: ReadOptions) -> Document:
        try:
            from docling.document_converter import DocumentConverter
        except ImportError:
            raise DependencyMissing(
                "docling is not installed",
                hint='install the pdf-layout extra: pip install "docmux[pdf-layout]"',
            ) from None

        try:
            result = DocumentConverter().convert(str(path))
            markdown = result.document.export_to_markdown()
        except Exception as exc:
            raise DocmuxError(f"docling failed to read {path.name}: {exc}") from None

        sink = AssetSink(options.assets_dir, options.assets_name)
        md = _extract_data_uri_images(markdown, sink)
        md = re.sub(r"\n{3,}", "\n\n", md).strip("\n") + "\n"

        pages: int | None = None
        try:
            pages = len(result.document.pages)
        except Exception:
            pages = None

        coverage = {
            "pages": pages,
            "pages_with_text": pages,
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
            losses=list[Loss](),
            warnings=[],
        )
        return Document(md=md, assets=sink.assets, manifest=manifest, path=path)
