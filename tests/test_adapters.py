from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pytest

from docmux.adapters import Adapter, AdapterRegistry, ReadOptions
from docmux.model import Document, Manifest


@dataclass
class DummyAdapter:
    name: str = "dummy"
    version: str = "0.1.0"
    formats: frozenset[str] = frozenset({"docx", "odt"})
    quality: int = 0

    def can_read(self, path: Path) -> bool:
        return path.exists()

    def read(self, path: Path, options: ReadOptions) -> Document:
        manifest = Manifest(source={}, adapter={}, output={}, coverage={}, stats={})
        return Document(md="", assets=[], manifest=manifest, path=path)


def test_dummy_adapter_satisfies_protocol() -> None:
    assert isinstance(DummyAdapter(), Adapter)


def test_read_options_defaults() -> None:
    options = ReadOptions()
    assert options.quality == "standard"
    assert options.pages is None
    assert options.slides is None
    assert options.sheets is None
    assert options.images == "hybrid"
    assert options.track_changes == "accept"
    assert options.encoding == "auto"
    assert options.vault is None
    assert options.timeout == 300
    assert options.max_pages == 500
    assert options.max_rows == 5000


def test_registry_register_and_get() -> None:
    registry = AdapterRegistry()
    adapter = DummyAdapter()
    registry.register(adapter)
    assert registry.get("dummy") is adapter
    assert registry.names() == ("dummy",)


def test_registry_rejects_duplicate() -> None:
    registry = AdapterRegistry()
    registry.register(DummyAdapter())
    with pytest.raises(ValueError, match="already registered"):
        registry.register(DummyAdapter())


def test_registry_unknown_adapter() -> None:
    registry = AdapterRegistry()
    with pytest.raises(LookupError):
        registry.get("missing")


def test_registry_for_format() -> None:
    registry = AdapterRegistry()
    registry.register(DummyAdapter())
    assert registry.for_format("docx") == (registry.get("dummy"),)
    assert registry.for_format(".DOCX") == (registry.get("dummy"),)
    assert registry.for_format("pdf") == ()


def test_registry_for_path_checks_can_read(tmp_path: Path) -> None:
    registry = AdapterRegistry()
    registry.register(DummyAdapter())
    existing = tmp_path / "file.docx"
    existing.write_text("x", encoding="utf-8")
    missing = tmp_path / "missing.docx"
    assert registry.for_path(existing) == (registry.get("dummy"),)
    assert registry.for_path(missing) == ()
    assert registry.for_path(tmp_path / "file.pdf") == ()
