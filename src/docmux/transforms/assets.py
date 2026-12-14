from __future__ import annotations

import mimetypes
from pathlib import Path

from docmux.model import Asset


class AssetSink:
    def __init__(self, assets_dir: Path | None, assets_name: str) -> None:
        self.dir = assets_dir
        self.assets_name = assets_name
        self.assets: list[Asset] = []
        self.renamed: dict[str, str] = {}
        self._counter = 0

    def add_bytes(
        self,
        data: bytes,
        suffix: str,
        media_type: str,
        original: str | None = None,
    ) -> str | None:
        if self.dir is None:
            return None
        self._counter += 1
        name = f"img-{self._counter:02d}{suffix.lower()}"
        target = self.dir / name
        target.write_bytes(data)
        self.assets.append(Asset(name=name, path=target, media_type=media_type))
        if original:
            self.renamed[original] = name
        return f"{self.assets_name}/{name}"

    def add_file(
        self,
        source: Path,
        original: str | None = None,
        media_type: str | None = None,
    ) -> str | None:
        guessed = mimetypes.guess_type(source.name)[0] or "application/octet-stream"
        return self.add_bytes(
            source.read_bytes(),
            source.suffix or ".bin",
            media_type or guessed,
            original or source.name,
        )
