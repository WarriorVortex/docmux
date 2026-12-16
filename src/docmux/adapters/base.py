from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Protocol, runtime_checkable

from docmux.model import Document


@dataclass(frozen=True)
class ReadOptions:
    quality: str = "standard"
    pages: str | None = None
    slides: str | None = None
    sheets: tuple[str, ...] | None = None
    images: str = "hybrid"
    track_changes: str = "accept"
    encoding: str = "auto"
    vault: Path | None = None
    timeout: int = 300
    max_pages: int = 500
    max_rows: int = 5000
    assets_dir: Path | None = None
    assets_name: str = "assets"
    format: str | None = None
    ocr: str = "auto"
    ocr_lang: str = "rus+eng"


@runtime_checkable
class Adapter(Protocol):
    name: str
    version: str
    formats: frozenset[str]
    quality: int

    def can_read(self, path: Path) -> bool: ...

    def read(self, path: Path, options: ReadOptions) -> Document: ...
