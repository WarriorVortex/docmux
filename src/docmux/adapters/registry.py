from __future__ import annotations

from pathlib import Path

from docmux.adapters.base import Adapter


class AdapterRegistry:
    def __init__(self) -> None:
        self._adapters: dict[str, Adapter] = {}

    def register(self, adapter: Adapter) -> None:
        if adapter.name in self._adapters:
            raise ValueError(f"adapter already registered: {adapter.name}")
        self._adapters[adapter.name] = adapter

    def get(self, name: str) -> Adapter:
        try:
            return self._adapters[name]
        except KeyError:
            raise LookupError(f"unknown adapter: {name}") from None

    def names(self) -> tuple[str, ...]:
        return tuple(self._adapters)

    def for_format(self, fmt: str) -> tuple[Adapter, ...]:
        normalized = fmt.lower().lstrip(".")
        return tuple(
            adapter for adapter in self._adapters.values() if normalized in adapter.formats
        )

    def for_path(self, path: Path) -> tuple[Adapter, ...]:
        return tuple(adapter for adapter in self.for_format(path.suffix) if adapter.can_read(path))
