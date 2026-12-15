from __future__ import annotations

import os
import re
import shutil
from collections.abc import Sequence
from contextlib import suppress
from pathlib import Path
from typing import Any

from docx import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docmux.checks import check_target
from docmux.dispatch import detect_format
from docmux.errors import (
    CorruptDocument,
    DocmuxError,
    UnsupportedFormat,
    ValidationFailed,
)
from docmux.model import BuildResult

DIMENSION_RE = re.compile(r"^(\d+(?:\.\d+)?)(cm|mm|in|px|pt)$")
CM_FACTORS = {"cm": 1.0, "mm": 0.1, "in": 2.54, "pt": 2.54 / 72.0, "px": 2.54 / 96.0}
EDGES = ("top", "left", "bottom", "right", "insideH", "insideV")


def _parse_dimension_cm(spec: str) -> float:
    match = DIMENSION_RE.match(spec.strip())
    if match is None:
        raise DocmuxError(
            f"invalid size: {spec}",
            hint="use a value like 12cm, 300px, 10mm, 4in or 72pt",
        )
    value = float(match.group(1))
    if value <= 0:
        raise DocmuxError(f"size must be positive: {spec}")
    return value * CM_FACTORS[match.group(2)]


def _set_table_borders(table: Any, points: float) -> None:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        raise DocmuxError("table has no properties element")
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    size = str(int(round(points * 8)))
    for edge in EDGES:
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")
        borders.append(element)
    tbl_pr.append(borders)


def _force_style_font(style: Any, family: str, size_pt: float, bold: bool, italic: bool) -> None:
    style.font.name = family
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.italic = italic
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), family)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if r_fonts.get(qn(attr)) is not None:
            del r_fonts.attrib[qn(attr)]


def _body_paragraphs(document: Any) -> list[Any]:
    from docx.text.paragraph import Paragraph

    return [Paragraph(element, document) for element in document.element.body.iter(qn("w:p"))]


def _replace_in_paragraph(paragraph: Any, old: str, new: str) -> int:
    replaced = 0
    cursor = 0
    while True:
        text = "".join(run.text for run in paragraph.runs)
        index = text.find(old, cursor)
        if index == -1:
            break
        end = index + len(old)
        spans: list[tuple[Any, int, int]] = []
        position = 0
        for run in paragraph.runs:
            run_text = run.text
            spans.append((run, position, position + len(run_text)))
            position += len(run_text)
        overlapping = [
            (run, start, stop)
            for run, start, stop in spans
            if start < end and stop > index and stop > start
        ]
        first_run, first_start, _ = overlapping[0]
        last_run, last_start, _ = overlapping[-1]
        prefix = first_run.text[: index - first_start]
        suffix = last_run.text[end - last_start :]
        if first_run is last_run:
            first_run.text = prefix + new + suffix
        else:
            first_run.text = prefix + new
            for run, _, _ in overlapping[1:-1]:
                run.text = ""
            last_run.text = suffix
        replaced += 1
        cursor = index + len(new)
    return replaced


def _table_at(document: Any, index: int) -> Any:
    tables = list(document.tables)
    if index < 1 or index > len(tables):
        raise DocmuxError(
            f"table {index} not found",
            hint=f"document has {len(tables)} table(s)",
        )
    return tables[index - 1]


def _set_repeat_header(table: Any, enabled: bool) -> None:
    rows = table.rows
    if not rows:
        raise DocmuxError("cannot set header repeat on an empty table")
    tr_pr = rows[0]._tr.get_or_add_trPr()
    existing = tr_pr.find(qn("w:tblHeader"))
    if enabled:
        if existing is None:
            element = OxmlElement("w:tblHeader")
            element.set(qn("w:val"), "true")
            tr_pr.append(element)
        else:
            existing.set(qn("w:val"), "true")
    elif existing is not None:
        tr_pr.remove(existing)


def edit(
    source: str | Path,
    *,
    out: str | Path | None = None,
    in_place: bool = False,
    margins: tuple[float, float, float, float] | None = None,
    image_width: Sequence[tuple[int, str]] | None = None,
    table_borders: Sequence[tuple[int | str, float]] | None = None,
    repeat_header: Sequence[tuple[int, bool]] | None = None,
    replace: Sequence[tuple[str, str]] | None = None,
    font: Sequence[tuple[str, str, float, Sequence[str]]] | None = None,
    dry_run: bool = False,
    backup: bool = True,
    validate: bool = True,
    profile: str | None = None,
) -> BuildResult:
    src = Path(source).expanduser().resolve()
    if not src.exists():
        raise DocmuxError(f"input file not found: {source}", hint="check the path")
    if not src.is_file():
        raise DocmuxError(f"input is not a file: {source}")
    try:
        fmt = detect_format(src)
    except UnsupportedFormat:
        raise UnsupportedFormat(f"edit supports docx only: {src.name}") from None
    if fmt != "docx":
        raise UnsupportedFormat(f"edit supports docx only: {src.name}")

    if in_place and out is not None:
        raise DocmuxError("specify either --out or --in-place, not both")
    if in_place:
        out_path = src
    elif out is not None:
        out_path = Path(out).expanduser().resolve()
        if out_path == src:
            raise DocmuxError("output path matches the source", hint="use --in-place")
    else:
        raise DocmuxError("output is required", hint="use --out or --in-place")

    operations = (
        bool(font)
        or margins is not None
        or bool(table_borders)
        or bool(repeat_header)
        or bool(image_width)
        or bool(replace)
    )
    if not operations:
        raise DocmuxError("no edit operations given")

    try:
        document = DocxDocument(str(src))
    except Exception as exc:
        raise CorruptDocument(f"cannot open docx: {exc}") from None

    plan: list[str] = []

    for style_name, family, size, flags in font or []:
        try:
            style = document.styles[style_name]
        except KeyError:
            raise DocmuxError(
                f"style not found: {style_name}",
                hint="use an existing style name",
            ) from None
        bold = "bold" in flags
        italic = "italic" in flags
        _force_style_font(style, family, size, bold, italic)
        suffix = ""
        if bold or italic:
            suffix = " (" + ", ".join(flag for flag in ("bold", "italic") if flag in flags) + ")"
        plan.append(f"set font {style_name} = {family} {size:g} pt{suffix}")

    if margins is not None:
        left, top, right, bottom = margins
        for section in document.sections:
            section.left_margin = Cm(left)
            section.top_margin = Cm(top)
            section.right_margin = Cm(right)
            section.bottom_margin = Cm(bottom)
        plan.append(f"set margins {left:g}/{top:g}/{right:g}/{bottom:g} cm")

    for target, points in table_borders or []:
        if target == "all":
            tables = list(document.tables)
            if not tables:
                raise DocmuxError("document has no tables")
            for table in tables:
                _set_table_borders(table, points)
            plan.append(f"set borders all tables = {points:g} pt")
        else:
            table = _table_at(document, int(target))
            _set_table_borders(table, points)
            plan.append(f"set borders table {target} = {points:g} pt")

    for index, enabled in repeat_header or []:
        table = _table_at(document, index)
        _set_repeat_header(table, enabled)
        plan.append(f"repeat header table {index} = {'on' if enabled else 'off'}")

    for index, spec in image_width or []:
        shapes = list(document.inline_shapes)
        if index < 1 or index > len(shapes):
            raise DocmuxError(
                f"image {index} not found",
                hint=f"document has {len(shapes)} inline image(s)",
            )
        shape = shapes[index - 1]
        width_cm = _parse_dimension_cm(spec)
        ratio = shape.height / shape.width if shape.width else 1.0
        shape.width = Cm(width_cm)
        shape.height = int(shape.width * ratio)
        plan.append(f"image {index} width = {spec}")

    paragraphs = _body_paragraphs(document)
    for old, new in replace or []:
        total = 0
        for paragraph in paragraphs:
            total += _replace_in_paragraph(paragraph, old, new)
        if total == 0:
            raise DocmuxError(
                f"text not found: {old!r}",
                hint="check the source text",
            )
        plan.append(f"replace {old!r} -> {new!r}")

    if dry_run:
        return BuildResult(
            path=out_path,
            format="docx",
            pages=None,
            stats={"operations": len(plan), "plan": plan},
            losses=[],
        )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = out_path.with_name(out_path.name + ".tmp")
    document.save(str(temp_path))
    if validate:
        report = check_target(temp_path, profile=profile)
        errors = [finding for finding in report.findings if finding.severity == "error"]
        if errors:
            with suppress(OSError):
                temp_path.unlink()
            first = errors[0]
            raise ValidationFailed(
                f"validation failed: {first.rule}: {first.message}",
                hint="document was not written",
            )
    if in_place and backup:
        backup_path = src.with_name(src.name + ".bak")
        shutil.copy2(src, backup_path)
    os.replace(temp_path, out_path)
    return BuildResult(
        path=out_path,
        format="docx",
        pages=None,
        stats={"operations": len(plan), "plan": plan},
        losses=[],
    )
