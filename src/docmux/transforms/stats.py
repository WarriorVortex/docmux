from __future__ import annotations

import re

HEADING_RE = re.compile(r"^#{1,6}\s+", re.MULTILINE)
IMAGE_RE = re.compile(r"!\[[^\]]*\]\([^)]+\)")
INLINE_MATH_RE = re.compile(r"(?<!\$)\$[^$\n]+\$(?!\$)")
TABLE_SEPARATOR_RE = re.compile(r"^(?=.*\|)\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)*\|?\s*$")
BLOCK_PREFIXES = ("#", "|", "```", ">", "- ", "* ", "+ ")


def _is_list_item(line: str) -> bool:
    stripped = line.lstrip()
    return bool(re.match(r"^\d+[.)]\s+", stripped))


def _count_paragraphs(lines: list[str]) -> int:
    count = 0
    in_code = False
    in_paragraph = False
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("```"):
            in_code = not in_code
            in_paragraph = False
            continue
        if in_code:
            continue
        if not stripped:
            in_paragraph = False
            continue
        is_block = stripped.startswith(BLOCK_PREFIXES) or _is_list_item(stripped)
        if is_block or TABLE_SEPARATOR_RE.match(stripped):
            in_paragraph = False
            continue
        if not in_paragraph:
            count += 1
            in_paragraph = True
    return count


def compute_stats(md: str) -> dict[str, int]:
    lines = md.splitlines()
    code_fences = sum(1 for line in lines if line.strip().startswith("```"))
    display_math = md.count("$$") // 2
    inline_math = len(INLINE_MATH_RE.findall(md))
    tables = sum(1 for line in lines if TABLE_SEPARATOR_RE.match(line.strip()))
    return {
        "headings": len(HEADING_RE.findall(md)),
        "paragraphs": _count_paragraphs(lines),
        "tables": tables,
        "images": len(IMAGE_RE.findall(md)),
        "equations": display_math + inline_math,
        "code_blocks": code_fences // 2,
    }
