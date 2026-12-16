from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docmux.contracts import MANIFEST_SCHEMA


@dataclass(frozen=True)
class Asset:
    name: str
    path: Path
    media_type: str
    width_px: int | None = None
    height_px: int | None = None


@dataclass(frozen=True)
class Locator:
    kind: str
    index: int
    line_start: int
    line_end: int
    name: str | None = None

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {
            "kind": self.kind,
            "index": self.index,
            "line_start": self.line_start,
            "line_end": self.line_end,
        }
        if self.name is not None:
            data["name"] = self.name
        return data


@dataclass(frozen=True)
class Loss:
    code: str
    severity: str
    count: int = 1
    where: str | None = None
    message: str = ""
    hint: str | None = None


@dataclass(frozen=True)
class Manifest:
    source: dict[str, Any]
    adapter: dict[str, Any]
    output: dict[str, Any]
    coverage: dict[str, Any]
    stats: dict[str, Any]
    losses: list[Loss] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    generator: dict[str, Any] = field(default_factory=dict)
    timing_ms: int = 0
    created: str = ""
    schema: str = MANIFEST_SCHEMA


@dataclass(frozen=True)
class Document:
    md: str
    assets: list[Asset]
    manifest: Manifest
    path: Path | None = None
    out: Path | None = None
    skipped: bool = False
    locators: tuple[Locator, ...] = ()


@dataclass(frozen=True)
class BuildResult:
    path: Path
    format: str
    pages: int | None = None
    stats: dict[str, Any] = field(default_factory=dict)
    losses: list[Loss] = field(default_factory=list)
