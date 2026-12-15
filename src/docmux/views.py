from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

from docx import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from docmux.dispatch import detect_format
from docmux.errors import CorruptDocument, DocmuxError, UnsupportedFormat

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EMU_PER_CM = 360000.0
TWIPS_PER_CM = 1440.0 / 2.54
VIEW_NAMES = ("structure", "styles", "layout", "tables", "media", "math")


def _local_name(element: Any) -> str:
    return str(element.tag).rpartition("}")[2]


def _body_blocks(doc: Any) -> list[tuple[str, Any]]:
    blocks: list[tuple[str, Any]] = []
    for child in doc.element.body:
        name = _local_name(child)
        if name in {"p", "tbl"}:
            blocks.append((name, child))
    return blocks


def _all_paragraphs(doc: Any) -> list[Any]:
    return list(doc.element.body.iter(qn("w:p")))


def _paragraph_from_element(doc: Any, element: Any) -> Paragraph:
    return Paragraph(element, doc)


def _style_chain(style: Any) -> list[Any]:
    chain: list[Any] = []
    current = style
    while current is not None and len(chain) < 20:
        chain.append(current)
        current = current.base_style
    return chain


def _outline_level(doc: Any, paragraph: Paragraph, element: Any) -> int | None:
    p_pr = element.find(qn("w:pPr"))
    if p_pr is not None:
        outline = p_pr.find(qn("w:outlineLvl"))
        if outline is not None:
            return int(outline.get(qn("w:val"))) + 1
    if paragraph.style is not None:
        for style in _style_chain(paragraph.style):
            p_pr_style = style.element.find(qn("w:pPr"))
            if p_pr_style is not None:
                outline = p_pr_style.find(qn("w:outlineLvl"))
                if outline is not None:
                    return int(outline.get(qn("w:val"))) + 1
    return None


def _doc_defaults(doc: Any) -> tuple[str | None, float | None]:
    defaults = doc.styles.element.find(qn("w:docDefaults"))
    if defaults is None:
        return None, None
    r_pr = defaults.find(f"{qn('w:rPrDefault')}/{qn('w:rPr')}")
    if r_pr is None:
        return None, None
    font = None
    size = None
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is not None:
        font = r_fonts.get(qn("w:ascii")) or r_fonts.get(qn("w:hAnsi"))
    sz = r_pr.find(qn("w:sz"))
    if sz is not None:
        try:
            size = int(sz.get(qn("w:val"))) / 2.0
        except (TypeError, ValueError):
            size = None
    return font, size


def _style_font(styles: list[Any]) -> str | None:
    for style in styles:
        if style.font.name:
            return str(style.font.name)
    return None


def _style_size(styles: list[Any]) -> float | None:
    for style in styles:
        if style.font.size is not None:
            return float(style.font.size.pt)
    return None


def _style_toggle(styles: list[Any], attr: str) -> bool | None:
    for style in styles:
        value = getattr(style.font, attr)
        if value is not None:
            return bool(value)
    return None


def _view_structure(doc: Any) -> dict[str, Any]:
    blocks: list[dict[str, Any]] = []
    paragraphs = 0
    tables = 0
    for kind, element in _body_blocks(doc):
        if kind == "p":
            paragraphs += 1
            paragraph = _paragraph_from_element(doc, element)
            style_name = paragraph.style.name if paragraph.style is not None else None
            blocks.append(
                {
                    "kind": "paragraph",
                    "index": paragraphs,
                    "style": style_name,
                    "outline_level": _outline_level(doc, paragraph, element),
                    "text": paragraph.text.strip()[:80],
                }
            )
        else:
            tables += 1
            table = Table(element, doc)
            blocks.append(
                {
                    "kind": "table",
                    "index": tables,
                    "rows": len(table.rows),
                    "columns": len(table.columns),
                }
            )
    return {
        "view": "structure",
        "total_blocks": len(blocks),
        "paragraphs": paragraphs,
        "tables": tables,
        "blocks": blocks,
    }


def _view_styles(doc: Any) -> dict[str, Any]:
    default_font, default_size = _doc_defaults(doc)
    used_styles: Counter[str] = Counter()
    fonts: Counter[tuple[str | None, float | None, bool, bool, str]] = Counter()

    for element in _all_paragraphs(doc):
        paragraph = _paragraph_from_element(doc, element)
        style = paragraph.style
        used_styles[style.name if style is not None else "None"] += 1
        paragraph_chain = _style_chain(style) if style is not None else []
        for run in paragraph.runs:
            if not run.text:
                continue
            run_style = run.style
            char_chain = (
                _style_chain(run_style)
                if run_style is not None and run_style.name != "Default Paragraph Font"
                else []
            )
            direct_font = run.font.name
            font = direct_font or _style_font(char_chain) or _style_font(paragraph_chain)
            font_source = "run" if direct_font else ("style" if font else "default")
            if font is None:
                font = default_font

            direct_size = run.font.size.pt if run.font.size is not None else None
            size = direct_size
            if size is None:
                size = _style_size(char_chain) or _style_size(paragraph_chain)
            size_source = "run" if direct_size is not None else ("style" if size else "default")
            if size is None:
                size = default_size

            direct_bold = run.font.bold
            bold = (
                bool(direct_bold)
                if direct_bold is not None
                else bool(
                    _style_toggle(char_chain, "bold")
                    if _style_toggle(char_chain, "bold") is not None
                    else (_style_toggle(paragraph_chain, "bold") or False)
                )
            )
            direct_italic = run.font.italic
            italic = (
                bool(direct_italic)
                if direct_italic is not None
                else bool(
                    _style_toggle(char_chain, "italic")
                    if _style_toggle(char_chain, "italic") is not None
                    else (_style_toggle(paragraph_chain, "italic") or False)
                )
            )
            if font_source == "run" or size_source == "run":
                source = "run"
            elif font_source == "style" or size_source == "style":
                source = "style"
            else:
                source = "default"
            fonts[(font, round(size, 2) if size is not None else None, bold, italic, source)] += 1

    return {
        "view": "styles",
        "defaults": {"font": default_font, "size_pt": default_size},
        "used": [
            {"style": name, "paragraphs": count}
            for name, count in sorted(used_styles.items(), key=lambda item: (-item[1], item[0]))
        ],
        "fonts": [
            {
                "font": key[0],
                "size_pt": key[1],
                "bold": key[2],
                "italic": key[3],
                "source": key[4],
                "runs": count,
            }
            for key, count in sorted(fonts.items(), key=lambda item: (-item[1], str(item[0])))
        ],
    }


def _view_layout(doc: Any) -> dict[str, Any]:
    sections: list[dict[str, Any]] = []
    for index, section in enumerate(doc.sections, start=1):
        width = section.page_width.cm if section.page_width is not None else None
        height = section.page_height.cm if section.page_height is not None else None
        landscape = width is not None and height is not None and width > height
        if section.orientation == WD_ORIENT.LANDSCAPE or landscape:
            orientation = "landscape"
        else:
            orientation = "portrait"
        header = section.header
        footer = section.footer
        header_text = "\n".join(p.text for p in header.paragraphs).strip()
        footer_text = "\n".join(p.text for p in footer.paragraphs).strip()
        break_type = getattr(section.start_type, "name", str(section.start_type)).lower()
        sections.append(
            {
                "index": index,
                "page_width_cm": round(width, 2) if width is not None else None,
                "page_height_cm": round(height, 2) if height is not None else None,
                "orientation": orientation,
                "margin_left_cm": round(section.left_margin.cm, 2),
                "margin_right_cm": round(section.right_margin.cm, 2),
                "margin_top_cm": round(section.top_margin.cm, 2),
                "margin_bottom_cm": round(section.bottom_margin.cm, 2),
                "header_distance_cm": round(section.header_distance.cm, 2),
                "footer_distance_cm": round(section.footer_distance.cm, 2),
                "header_text": header_text or None,
                "footer_text": footer_text or None,
                "header_linked": bool(header.is_linked_to_previous),
                "footer_linked": bool(footer.is_linked_to_previous),
                "break_type": break_type,
            }
        )
    return {"view": "layout", "sections": sections}


def _table_borders(table: Any) -> dict[str, float | None] | None:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        return None
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        return None
    result: dict[str, float | None] = {}
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None or element.get(qn("w:val")) in {None, "nil", "none"}:
            result[edge] = None
            continue
        size = element.get(qn("w:sz"))
        result[edge] = int(size) / 8.0 if size is not None else None
    return result


def _view_tables(doc: Any) -> dict[str, Any]:
    tables: list[dict[str, Any]] = []
    for table_index, element in enumerate(doc.element.body.iter(qn("w:tbl")), start=1):
        table = Table(element, doc)
        grid = element.find(qn("w:tblGrid"))
        widths: list[float] = []
        if grid is not None:
            for column in grid.findall(qn("w:gridCol")):
                width = column.get(qn("w:w"))
                if width is not None:
                    widths.append(round(int(width) / TWIPS_PER_CM, 2))
        tbl_pr = element.find(qn("w:tblPr"))
        header_repeat = False
        autofit = True
        if tbl_pr is not None:
            layout = tbl_pr.find(qn("w:tblLayout"))
            if layout is not None and layout.get(qn("w:type")) == "fixed":
                autofit = False
        rows = element.findall(qn("w:tr"))
        if rows:
            first_tr_pr = rows[0].find(qn("w:trPr"))
            if first_tr_pr is not None:
                header = first_tr_pr.find(qn("w:tblHeader"))
                if header is not None and header.get(qn("w:val")) not in {"false", "0"}:
                    header_repeat = True
        cells: list[dict[str, Any]] = []
        for row_index, row in enumerate(rows, start=1):
            column_cursor = 0
            for cell in row.findall(qn("w:tc")):
                tc_pr = cell.find(qn("w:tcPr"))
                span = 1
                merge: str | None = None
                shaded = False
                if tc_pr is not None:
                    grid_span = tc_pr.find(qn("w:gridSpan"))
                    if grid_span is not None and grid_span.get(qn("w:val")):
                        span = int(grid_span.get(qn("w:val")))
                    v_merge = tc_pr.find(qn("w:vMerge"))
                    if v_merge is not None:
                        value = v_merge.get(qn("w:val"))
                        merge = "restart" if value == "restart" else "continue"
                    shd = tc_pr.find(qn("w:shd"))
                    if shd is not None and (shd.get(qn("w:fill")) or "auto").upper() not in {
                        "AUTO",
                        "FFFFFF",
                    }:
                        shaded = True
                text = "".join(t.text or "" for t in cell.iter(qn("w:t"))).strip()
                cells.append(
                    {
                        "row": row_index,
                        "col": column_cursor + 1,
                        "text": text,
                        "grid_span": span,
                        "v_merge": merge,
                        "shaded": shaded,
                    }
                )
                column_cursor += span
        tables.append(
            {
                "index": table_index,
                "rows": len(table.rows),
                "columns": len(table.columns),
                "style": table.style.name if table.style is not None else None,
                "widths_cm": widths,
                "borders_pt": _table_borders(table),
                "header_repeat": header_repeat,
                "autofit": autofit,
                "cells": cells,
            }
        )
    return {"view": "tables", "tables": tables}


def _view_media(doc: Any) -> dict[str, Any]:
    images: list[dict[str, Any]] = []
    index = 0
    for drawing in doc.element.body.iter(qn("w:drawing")):
        for child in drawing:
            anchor_kind = _local_name(child)
            if anchor_kind not in {"inline", "anchor"}:
                continue
            extent = child.find(f"{{{WP}}}extent")
            width_cm = None
            height_cm = None
            if extent is not None:
                width_cm = round(int(extent.get("cx")) / EMU_PER_CM, 2)
                height_cm = round(int(extent.get("cy")) / EMU_PER_CM, 2)
            doc_pr = child.find(f"{{{WP}}}docPr")
            alt = doc_pr.get("descr") if doc_pr is not None else None
            name = doc_pr.get("name") if doc_pr is not None else None
            blip = next(child.iter(f"{{{A}}}blip"), None)
            rel_id = None
            if blip is not None:
                rel_id = blip.get(f"{{{R}}}embed") or blip.get(f"{{{R}}}link")
            file_name = None
            media_type = None
            if rel_id and rel_id in doc.part.rels:
                rel = doc.part.rels[rel_id]
                if rel.is_external:
                    file_name = str(rel.target_ref)
                else:
                    part = rel.target_part
                    file_name = str(part.partname).lstrip("/")
                    media_type = str(part.content_type)
            index += 1
            images.append(
                {
                    "index": index,
                    "file": file_name,
                    "media_type": media_type,
                    "width_cm": width_cm,
                    "height_cm": height_cm,
                    "anchor": anchor_kind,
                    "alt": alt or None,
                    "name": name,
                }
            )
    return {"view": "media", "images": images}


def _view_math(doc: Any) -> dict[str, Any]:
    paragraphs = list(doc.element.body.iter(qn("w:p")))
    paragraph_index = {id(element): index for index, element in enumerate(paragraphs, start=1)}
    equations: list[dict[str, Any]] = []
    for element in doc.element.body.iter(f"{{{M}}}oMath"):
        display = False
        paragraph_element = None
        parent = element.getparent()
        while parent is not None:
            name = _local_name(parent)
            if name == "oMathPara":
                display = True
            if name == "p":
                paragraph_element = parent
                break
            parent = parent.getparent()
        text = "".join(t.text or "" for t in element.iter(f"{{{M}}}t"))
        equations.append(
            {
                "index": len(equations) + 1,
                "paragraph": paragraph_index.get(id(paragraph_element))
                if paragraph_element is not None
                else None,
                "display": display,
                "text": text,
            }
        )
    return {"view": "math", "count": len(equations), "equations": equations}


VIEWS = {
    "structure": _view_structure,
    "styles": _view_styles,
    "layout": _view_layout,
    "tables": _view_tables,
    "media": _view_media,
    "math": _view_math,
}


def _select_value(data: Any, path: str) -> Any:
    current = data
    for token in path.split("."):
        if isinstance(current, dict):
            if token not in current:
                raise DocmuxError(
                    f"select path not found: {path}",
                    hint="check the view keys",
                )
            current = current[token]
        elif isinstance(current, list):
            try:
                index = int(token)
            except ValueError:
                raise DocmuxError(f"select path expects a list index: {path}") from None
            if index < 1 or index > len(current):
                raise DocmuxError(
                    f"select index is out of range: {path}",
                    hint="list indices are 1-based",
                )
            current = current[index - 1]
        else:
            raise DocmuxError(f"select path cannot descend into a scalar: {path}")
    return current


def _limit_lists(value: Any, max_items: int) -> Any:
    if isinstance(value, list):
        return [_limit_lists(item, max_items) for item in value[:max_items]]
    if isinstance(value, dict):
        return {key: _limit_lists(item, max_items) for key, item in value.items()}
    return value


def inspect_docx(
    source: str | Path,
    *,
    view: str,
    select: str | None = None,
    table: int | None = None,
    max_items: int = 50,
) -> Any:
    path = Path(source).expanduser().resolve()
    if not path.exists():
        raise DocmuxError(f"inspect target not found: {source}", hint="check the path")
    if not path.is_file():
        raise DocmuxError(f"inspect target is not a file: {source}")
    try:
        fmt = detect_format(path)
    except UnsupportedFormat:
        raise UnsupportedFormat(f"inspect supports docx only: {path.name}") from None
    if fmt != "docx":
        raise UnsupportedFormat(f"inspect supports docx only: {path.name}")
    try:
        document = DocxDocument(str(path))
    except Exception as exc:
        raise CorruptDocument(f"cannot open docx: {exc}") from None
    builder = VIEWS.get(view)
    if builder is None:
        raise DocmuxError(
            f"unknown view: {view}",
            hint=f"available views: {', '.join(VIEW_NAMES)}",
        )
    data = builder(document)
    if table is not None:
        if view != "tables":
            raise DocmuxError("--table is supported only with --view tables")
        tables = data.get("tables", [])
        if table < 1 or table > len(tables):
            raise DocmuxError(
                f"table {table} not found",
                hint=f"document has {len(tables)} table(s)",
            )
        data = {"view": "tables", "tables": [tables[table - 1]]}
    if select:
        data = _select_value(data, select)
    return _limit_lists(data, max_items)
