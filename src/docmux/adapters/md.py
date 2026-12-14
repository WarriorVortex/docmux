from __future__ import annotations

import re
from pathlib import Path

from docmux.adapters.base import ReadOptions
from docmux.errors import DocmuxError
from docmux.model import Document, Manifest
from docmux.version import __version__

NULL_COVERAGE = {"pages": None, "pages_with_text": None, "slides": None, "sheets": None}


def decode_bytes(data: bytes, encoding: str) -> str:
    if encoding != "auto":
        try:
            return data.decode(encoding)
        except (LookupError, UnicodeDecodeError) as exc:
            raise DocmuxError(f"cannot decode input as {encoding}: {exc}") from None
    if data.startswith(b"\xef\xbb\xbf"):
        data = data[3:]
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("cp1251", errors="replace")


def normalize_markdown(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.lstrip("\ufeff")
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip("\n") + "\n"


class MdAdapter:
    name = "md"
    version = __version__
    formats = frozenset({"md"})
    quality = 0

    def can_read(self, path: Path) -> bool:
        return True

    def read(self, path: Path, options: ReadOptions) -> Document:
        text = decode_bytes(path.read_bytes(), options.encoding)
        md = normalize_markdown(text)
        manifest = Manifest(
            source={},
            adapter={"name": self.name, "version": self.version, "quality": self.quality},
            output={},
            coverage=dict(NULL_COVERAGE),
            stats={},
        )
        return Document(md=md, assets=[], manifest=manifest, path=path)
