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


@dataclass(frozen=True)
class BuildResult:
    path: Path
    format: str
    pages: int | None = None
    stats: dict[str, Any] = field(default_factory=dict)
    losses: list[Loss] = field(default_factory=list)
