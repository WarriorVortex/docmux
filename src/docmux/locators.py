from __future__ import annotations

import json
from collections.abc import Sequence
from pathlib import Path

from docmux.contracts import LOCATORS_SCHEMA
from docmux.model import Locator


def compose_segments(
    segments: Sequence[tuple[str, int, str | None, str]],
) -> tuple[str, tuple[Locator, ...]]:
    parts: list[str] = []
    locators: list[Locator] = []
    line = 1
    for kind, index, name, raw_text in segments:
        text = raw_text.strip("\n")
        if not text:
            continue
        line_start = line
        line_count = text.count("\n") + 1
        line_end = line_start + line_count - 1
        parts.append(text)
        locators.append(
            Locator(
                kind=kind,
                index=index,
                line_start=line_start,
                line_end=line_end,
                name=name,
            )
        )
        line = line_end + 2
    if not parts:
        return "\n", ()
    md = "\n\n".join(parts).strip("\n") + "\n"
    return md, tuple(locators)


def write_locators(path: Path, locators: Sequence[Locator]) -> None:
    payload = {
        "schema": LOCATORS_SCHEMA,
        "units": [locator.to_dict() for locator in locators],
    }
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )


def load_locators(path: Path) -> tuple[Locator, ...]:
    if not path.is_file():
        return ()
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or data.get("schema") != LOCATORS_SCHEMA:
        raise ValueError("unsupported locators schema")
    units = data.get("units")
    if not isinstance(units, list):
        raise ValueError("invalid locators units")
    locators: list[Locator] = []
    for item in units:
        if not isinstance(item, dict):
            continue
        kind = item.get("kind")
        index = item.get("index")
        line_start = item.get("line_start")
        line_end = item.get("line_end")
        name = item.get("name")
        if (
            not isinstance(kind, str)
            or not isinstance(index, int)
            or not isinstance(line_start, int)
            or not isinstance(line_end, int)
        ):
            continue
        locators.append(
            Locator(
                kind=kind,
                index=index,
                line_start=line_start,
                line_end=line_end,
                name=name if isinstance(name, str) else None,
            )
        )
    return tuple(locators)
