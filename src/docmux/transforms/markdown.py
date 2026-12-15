from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from docmux.losses import make_loss
from docmux.model import Loss
from docmux.transforms.html_tables import convert_html_tables

FENCE_RE = re.compile(r"^```.*?^```[ \t]*$", re.MULTILINE | re.DOTALL)
FENCE_TITLE_RE = re.compile(r'^```([A-Za-z0-9_+-]+)\s+title="([^"]+)"\s*$', re.MULTILINE)
EMBED_RE = re.compile(r"!\[\[([^\]|]+)(?:\|(\d+)(?:x\d+)?)?\]\]")
WIKILINK_RE = re.compile(r"\[\[([^\]|]+)(?:\|([^\]]+))?\]\]")
CALLOUT_RE = re.compile(r"^>\s*\[!([A-Za-z-]+)\]\s*(.*)$", re.MULTILINE)
HIGHLIGHT_RE = re.compile(r"==([^=\n]+)==")
BLOCK_REF_RE = re.compile(r"[ \t]+\^[A-Za-z0-9-]+(?=[ \t]*$)", re.MULTILINE)
HEADING_RE = re.compile(r"^#{4,6}\s+(.*)$", re.MULTILINE)
COMMENT_RE = re.compile(r"%%.*?%%", re.DOTALL)

LOSS_MESSAGES = {
    "obsidian.comment": "obsidian comment removed",
    "links.wikilink": "wikilink replaced with text",
    "links.block": "block reference removed",
    "obsidian.callout": "callout converted to a quote",
    "dialect.heading-level": "heading level 4-6 reduced to 3",
}


def _normalize_fence(block: str) -> str:
    first_line, _, rest = block.partition("\n")
    match = FENCE_TITLE_RE.match(first_line)
    if match is None:
        return block
    language, title = match.group(1), match.group(2)
    return f'``` {{.{language} title="{title}"}}\n{rest}'


def _embed_to_markdown(match: re.Match[str], base_dir: Path | None) -> str:
    name = match.group(1).strip()
    size = match.group(2)
    relative = f"assets/{name}"
    if base_dir is not None and not (base_dir / relative).is_file() and (base_dir / name).is_file():
        relative = name
    attributes = f"{{width={size}px}}" if size else ""
    return f"![{name}]({relative}){attributes}"


def preprocess_markdown(
    text: str,
    *,
    dialect: str = "auto",
    base_dir: Path | None = None,
) -> tuple[str, list[Loss]]:
    text = text.replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff")
    counts: Counter[str] = Counter()

    def transform_prose(segment: str) -> str:
        segment = convert_html_tables(segment)
        segment, removed = COMMENT_RE.subn("", segment)
        counts["obsidian.comment"] += removed
        if dialect != "gfm":
            segment = EMBED_RE.sub(lambda match: _embed_to_markdown(match, base_dir), segment)

            def wikilink(match: re.Match[str]) -> str:
                target = match.group(1).strip()
                alias = match.group(2)
                counts["links.wikilink"] += 1
                if "#^" in target:
                    counts["links.block"] += 1
                    return (alias or target.split("#")[0]).strip()
                if alias:
                    return alias.strip()
                if target.startswith("#"):
                    return target[1:].strip()
                return target.split("#")[-1].strip()

            segment = WIKILINK_RE.sub(wikilink, segment)

            def callout(match: re.Match[str]) -> str:
                counts["obsidian.callout"] += 1
                title = match.group(2).strip() or match.group(1).capitalize()
                return f"> **{title}**"

            segment = CALLOUT_RE.sub(callout, segment)
            segment, removed_refs = BLOCK_REF_RE.subn("", segment)
            counts["links.block"] += removed_refs
            segment = HIGHLIGHT_RE.sub(r"[\1]{.docmux-mark}", segment)

        def lower_heading(match: re.Match[str]) -> str:
            counts["dialect.heading-level"] += 1
            return "### " + match.group(1)

        return HEADING_RE.sub(lower_heading, segment)

    parts: list[str] = []
    position = 0
    for match in FENCE_RE.finditer(text):
        parts.append(transform_prose(text[position : match.start()]))
        parts.append(_normalize_fence(match.group(0)))
        position = match.end()
    parts.append(transform_prose(text[position:]))
    result = "".join(parts)

    losses = [
        make_loss(code, count=count, message=LOSS_MESSAGES[code])
        for code, count in counts.items()
        if count
    ]
    return result, losses


def apply_typography(text: str) -> str:
    text = re.sub(r" -- ", " — ", text)
    text = re.sub(r" - ", " — ", text)
    text = re.sub(r"[ \t]+([,.;:!?])", r"\1", text)
    return text
