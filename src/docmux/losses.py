from __future__ import annotations

from typing import Final

from docmux.model import Loss

SEVERITY: Final[dict[str, str]] = {
    "headings.none": "warning",
    "styles.custom": "info",
    "numbering.auto": "info",
    "tables.merged": "warning",
    "tables.nested": "warning",
    "images.skipped": "info",
    "images.disabled": "info",
    "images.background": "info",
    "images.anchored": "warning",
    "images.external": "warning",
    "images.svg": "warning",
    "headers.footers": "info",
    "comments": "info",
    "tracked-changes": "warning",
    "math.unsupported": "warning",
    "pptx.smartart": "warning",
    "pptx.grouped": "info",
    "pptx.chart": "info",
    "xlsx.formulas": "info",
    "pdf.layout": "warning",
    "pdf.tables": "warning",
    "pdf.scanned": "error",
    "pdf.ocr": "info",
    "links.wikilink": "info",
    "links.block": "info",
    "obsidian.callout": "info",
    "obsidian.comment": "info",
    "html.raw": "warning",
    "dialect.heading-level": "info",
    "code.long-line": "info",
    "build.footnotes": "warning",
    "assets.unresolved": "error",
    "legacy.format": "error",
}


def make_loss(
    code: str,
    *,
    count: int = 1,
    where: str | None = None,
    message: str = "",
    hint: str | None = None,
) -> Loss:
    return Loss(
        code=code,
        severity=SEVERITY[code],
        count=count,
        where=where,
        message=message,
        hint=hint,
    )
