from __future__ import annotations

import zipfile
from pathlib import Path

from docmux.adapters import Adapter, AdapterRegistry
from docmux.adapters.docling import DoclingAdapter
from docmux.adapters.md import MdAdapter
from docmux.adapters.pandoc import PANDOC_FORMATS, PandocAdapter
from docmux.adapters.pdf import PdfAdapter
from docmux.adapters.pptx import PptxAdapter
from docmux.adapters.xlsx import XlsxAdapter
from docmux.errors import DependencyMissing, UnsupportedFormat

EXTENSION_FORMATS = {
    ".md": "md",
    ".markdown": "md",
    ".htm": "html",
    ".html": "html",
    ".rtf": "rtf",
    ".odt": "odt",
    ".epub": "epub",
    ".docx": "docx",
    ".pptx": "pptx",
    ".xlsx": "xlsx",
    ".pdf": "pdf",
}
LEGACY_EXTENSIONS = {".doc", ".ppt", ".xls"}
OLE2_MAGIC = b"\xd0\xcf\x11\xe0"


def _zip_format(path: Path) -> str | None:
    try:
        with zipfile.ZipFile(path) as archive:
            names = set(archive.namelist())
            if "word/document.xml" in names:
                return "docx"
            if "ppt/presentation.xml" in names:
                return "pptx"
            if "xl/workbook.xml" in names:
                return "xlsx"
            if "mimetype" in names:
                mimetype = archive.read("mimetype").decode("ascii", "ignore").strip()
                if mimetype == "application/vnd.oasis.opendocument.text":
                    return "odt"
                if mimetype == "application/epub+zip":
                    return "epub"
            if "META-INF/container.xml" in names:
                return "epub"
    except (zipfile.BadZipFile, OSError):
        return None
    return None


def detect_format(path: Path) -> str:
    suffix = path.suffix.lower()
    try:
        with path.open("rb") as handle:
            head = handle.read(8)
    except OSError as exc:
        raise UnsupportedFormat(f"cannot read {path}: {exc}") from None

    if head.startswith(b"%PDF"):
        return "pdf"
    if head.startswith(OLE2_MAGIC):
        raise UnsupportedFormat(
            "legacy office format is not supported",
            hint="convert the file to docx, pptx or xlsx first",
        )
    if head.startswith(b"PK"):
        zip_format = _zip_format(path)
        if zip_format is not None:
            return zip_format
    if suffix in LEGACY_EXTENSIONS:
        raise UnsupportedFormat(
            "legacy office format is not supported",
            hint="convert the file to docx, pptx or xlsx first",
        )
    fmt = EXTENSION_FORMATS.get(suffix)
    if fmt is None:
        raise UnsupportedFormat(
            f"unsupported format: {path.name}",
            hint="supported: docx, pptx, xlsx, pdf, html, odt, rtf, epub, md",
        )
    return fmt


def build_registry() -> AdapterRegistry:
    registry = AdapterRegistry()
    constructors: tuple[type, ...] = (
        PandocAdapter,
        PptxAdapter,
        XlsxAdapter,
        PdfAdapter,
        DoclingAdapter,
        MdAdapter,
    )
    for constructor in constructors:
        try:
            registry.register(constructor())
        except DependencyMissing:
            continue
    return registry


def select_adapter(
    registry: AdapterRegistry,
    path: Path,
    fmt: str,
    *,
    name: str = "auto",
    quality: str = "standard",
) -> tuple[Adapter, list[str]]:
    warnings: list[str] = []
    if name != "auto":
        try:
            adapter = registry.get(name)
        except LookupError:
            raise UnsupportedFormat(
                f"unknown adapter: {name}", hint="run a read with --adapter auto"
            ) from None
        if fmt not in adapter.formats or not adapter.can_read(path):
            raise UnsupportedFormat(f"adapter {name} cannot read {fmt}")
        return adapter, warnings

    candidates = [adapter for adapter in registry.for_format(fmt) if adapter.can_read(path)]
    if not candidates:
        if fmt in PANDOC_FORMATS:
            raise DependencyMissing(
                f"pandoc is required to read {fmt}",
                hint="install pandoc 3.1 or newer",
            )
        raise UnsupportedFormat(f"no adapter can read {fmt}")

    ordered = sorted(candidates, key=lambda adapter: (adapter.quality, adapter.name))
    if quality == "high":
        high = [adapter for adapter in ordered if adapter.quality >= 1]
        if high:
            return high[-1], warnings
        warnings.append(f"quality 'high' is not supported for {fmt}; used standard")
        return ordered[0], warnings
    return ordered[0], warnings
