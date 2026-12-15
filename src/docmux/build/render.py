from __future__ import annotations

import re
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

import math2docx
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph
from PIL import Image as PILImage

from docmux.errors import AssetMissing, DocmuxError
from docmux.losses import make_loss
from docmux.model import Loss

PLAIN_WRAPPERS = {
    "Emph",
    "Strong",
    "Strikeout",
    "SmallCaps",
    "Superscript",
    "Subscript",
    "Underline",
}
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
CAPTION_PREFIX_RE = r"^(?P<word>Рисунок|Таблица)\s*(?P<number>\d+)?\s*[—–-]?\s*(?P<rest>.*)$"
CONTROL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
FOOTNOTES_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _footnotes_xml(notes: list[str]) -> bytes:
    items = [
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r>'
        "<w:separator/></w:r></w:p></w:footnote>",
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r>'
        "<w:continuationSeparator/></w:r></w:p></w:footnote>",
    ]
    for index, text in enumerate(notes, start=1):
        items.append(
            f'<w:footnote w:id="{index}"><w:p><w:pPr>'
            '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
            "<w:footnoteRef/></w:r>"
            '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" '
            'w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
            '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>'
            f'<w:t xml:space="preserve"> {escape(text)}</w:t></w:r>'
            "</w:p></w:footnote>"
        )
    payload = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:footnotes xmlns:w="{W_NS}">{"".join(items)}</w:footnotes>'
    )
    return payload.encode("utf-8")


def _attach_footnotes(document: Any, notes: list[str]) -> None:
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part

    part = Part(
        PackURI("/word/footnotes.xml"),
        FOOTNOTES_CT,
        _footnotes_xml(notes),
        document.part.package,
    )
    document.part.relate_to(part, FOOTNOTES_RT)


def plain_inlines(inlines: list[dict[str, Any]]) -> str:
    parts: list[str] = []
    for node in inlines:
        kind = node.get("t")
        content: Any = node.get("c")
        if kind == "Str":
            parts.append(str(content))
        elif kind in {"Space", "SoftBreak", "LineBreak"}:
            parts.append(" ")
        elif kind in {"Code", "Math"}:
            parts.append(str(content[1]))
        elif kind in PLAIN_WRAPPERS:
            parts.append(plain_inlines(content))
        elif kind in {"Span", "Link", "Image", "Quoted"}:
            parts.append(plain_inlines(content[1]))
        elif kind == "Note":
            parts.append(plain_blocks(content))
        elif kind == "RawInline":
            continue
    return "".join(parts)


def plain_blocks(blocks: list[dict[str, Any]]) -> str:
    parts: list[str] = []
    for block in blocks:
        kind = block.get("t")
        content: Any = block.get("c")
        if kind in {"Para", "Plain"}:
            parts.append(plain_inlines(content))
        elif kind == "Header":
            parts.append(plain_inlines(content[2]))
        elif kind == "CodeBlock":
            parts.append(str(content[1]))
        elif kind == "BlockQuote":
            parts.append(plain_blocks(content))
        elif kind == "Div":
            parts.append(plain_blocks(content[1]))
        elif kind == "Figure":
            parts.append(plain_blocks(content[2]))
        elif kind == "BulletList":
            parts.extend(plain_blocks(item) for item in content)
        elif kind == "OrderedList":
            parts.extend(plain_blocks(item) for item in content[1])
    return " ".join(part for part in parts if part).strip()


def _rgb(hex_color: str) -> RGBColor:
    value = hex_color.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def _force_font(
    style: Any,
    name: str,
    size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
) -> None:
    style.font.name = name
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), name)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if r_fonts.get(qn(attr)) is not None:
            del r_fonts.attrib[qn(attr)]
    if size is not None:
        style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if color is not None:
        style.font.color.rgb = _rgb(color)
        color_el = r_pr.find(qn("w:color"))
        if color_el is not None and color_el.get(qn("w:themeColor")):
            del color_el.attrib[qn("w:themeColor")]


def _add_style(doc: Any, name: str, base: str = "Normal") -> Any:
    try:
        return doc.styles[name]
    except KeyError:
        style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles[base]
        return style


def _set_table_borders(table: Any, points: float) -> None:
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    size = str(int(round(points * 8)))
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")
        borders.append(element)
    tbl_pr.append(borders)


def _set_repeat_header(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    element = OxmlElement("w:tblHeader")
    element.set(qn("w:val"), "true")
    tr_pr.append(element)


class DocxWriter:
    def __init__(
        self,
        profile: dict[str, Any],
        base_dirs: list[Path],
        metadata: dict[str, str] | None = None,
    ) -> None:
        self.profile = profile
        self.base_dirs = base_dirs
        self.doc = Document()
        self.counters = {"figure": 0, "table": 0}
        self.footnotes: list[str] = []
        self.losses: list[Loss] = []
        self.warnings: list[str] = []
        self._inline_images: list[dict[str, Any]] = []
        self._setup_page()
        self._setup_styles()
        if metadata:
            self._apply_metadata(metadata)

    def _setup_page(self) -> None:
        section = self.doc.sections[0]
        page = self.profile["page"]
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(float(page["margin_left_cm"]))
        section.right_margin = Cm(float(page["margin_right_cm"]))
        section.top_margin = Cm(float(page["margin_top_cm"]))
        section.bottom_margin = Cm(float(page["margin_bottom_cm"]))
        section.header_distance = Cm(float(page["header_distance_cm"]))
        section.footer_distance = Cm(float(page["footer_distance_cm"]))

    def _setup_styles(self) -> None:
        profile = self.profile
        body_font = str(profile["fonts"]["body"])
        code_font = str(profile["fonts"]["code"])
        sizes = profile["sizes"]
        paragraph = profile["paragraph"]
        caption = profile["caption"]
        caption_color = str(caption["color"]).lstrip("#")

        normal = self.doc.styles["Normal"]
        _force_font(normal, body_font, float(sizes["body_pt"]), color="000000")
        fmt = normal.paragraph_format
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt.line_spacing = float(paragraph["line_spacing"])
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(float(paragraph["space_after_pt"]))
        fmt.first_line_indent = Cm(float(paragraph["first_line_indent_cm"]))
        fmt.widow_control = True

        headings = (
            ("Heading 1", float(sizes["h1_pt"]), 18, 6),
            ("Heading 2", float(sizes["h2_pt"]), 8, 6),
            ("Heading 3", float(sizes["h3_pt"]), 2, 0),
        )
        for name, size, before, after in headings:
            style = self.doc.styles[name]
            _force_font(style, body_font, size, bold=True, italic=False, color="000000")
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            style.paragraph_format.space_before = Pt(before)
            style.paragraph_format.space_after = Pt(after)
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.keep_together = True
            style.paragraph_format.first_line_indent = Cm(0)

        cap_style = _add_style(self.doc, "DocmuxCaption")
        _force_font(
            cap_style,
            body_font,
            float(sizes["body_pt"]),
            bold=False,
            italic=bool(caption["italic"]),
            color=caption_color,
        )
        cap_style.paragraph_format.space_before = Pt(2)
        cap_style.paragraph_format.space_after = Pt(0)
        cap_style.paragraph_format.first_line_indent = Cm(0)

        figure_caption = _add_style(self.doc, "DocmuxCaptionFigure", "DocmuxCaption")
        figure_caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        table_caption = _add_style(self.doc, "DocmuxCaptionTable", "DocmuxCaption")
        table_caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

        code_style = _add_style(self.doc, "DocmuxCode")
        _force_font(
            code_style,
            code_font,
            float(sizes["code_pt"]),
            bold=False,
            italic=False,
            color="000000",
        )
        code_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        code_style.paragraph_format.line_spacing = 1.0
        code_style.paragraph_format.space_before = Pt(0)
        code_style.paragraph_format.space_after = Pt(0)
        code_style.paragraph_format.first_line_indent = Cm(0)

        code_title = _add_style(self.doc, "DocmuxCodeTitle", "Heading 2")
        code_title.font.italic = bool(profile["code"]["title_italic"])
        title_pr = code_title.element.get_or_add_pPr()
        for element in title_pr.findall(qn("w:outlineLvl")):
            title_pr.remove(element)
        outline = OxmlElement("w:outlineLvl")
        outline.set(qn("w:val"), "9")
        title_pr.append(outline)

        table_text = _add_style(self.doc, "DocmuxTableText")
        _force_font(table_text, body_font, float(sizes["body_pt"]), color="000000")
        table_text.paragraph_format.line_spacing = 1.0
        table_text.paragraph_format.space_before = Pt(0)
        table_text.paragraph_format.space_after = Pt(0)
        table_text.paragraph_format.first_line_indent = Cm(0)

        table_header = _add_style(self.doc, "DocmuxTableHeader", "DocmuxTableText")
        table_header.font.bold = True
        table_header.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

        formula = _add_style(self.doc, "DocmuxFormula")
        formula.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        formula.paragraph_format.space_before = Pt(6)
        formula.paragraph_format.space_after = Pt(6)
        formula.paragraph_format.first_line_indent = Cm(0)

    def _apply_metadata(self, metadata: dict[str, str]) -> None:
        title = metadata.get("title")
        if title:
            self.doc.core_properties.title = title
        author = metadata.get("author")
        if author:
            self.doc.core_properties.author = author

    def _add_run(
        self,
        paragraph: Paragraph,
        text: str,
        *,
        bold: bool = False,
        italic: bool = False,
        strike: bool = False,
        highlight: bool = False,
        superscript: bool = False,
        subscript: bool = False,
        underline: bool = False,
        code: bool = False,
    ) -> Any:
        run = paragraph.add_run(CONTROL_CHARS_RE.sub(" ", str(text)))
        if bold:
            run.bold = True
        if italic:
            run.italic = True
        if strike:
            run.font.strike = True
        if underline:
            run.font.underline = True
        if superscript:
            run.font.superscript = True
        if subscript:
            run.font.subscript = True
        if highlight:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
        if code:
            self._style_code_run(run)
        return run

    def _style_code_run(self, run: Any) -> None:
        font_name = str(self.profile["fonts"]["code"])
        run.font.name = font_name
        run.font.size = Pt(float(self.profile["sizes"]["body_pt"]))
        r_pr = run._element.get_or_add_rPr()
        r_fonts = r_pr.get_or_add_rFonts()
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            r_fonts.set(qn(attr), font_name)

    def _add_hyperlink(self, paragraph: Paragraph, url: str, text: str) -> None:
        part = paragraph.part
        rel_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), rel_id)
        run = OxmlElement("w:r")
        props = OxmlElement("w:rPr")
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "0563C1")
        props.append(color)
        underline = OxmlElement("w:u")
        underline.set(qn("w:val"), "single")
        props.append(underline)
        run.append(props)
        text_element = OxmlElement("w:t")
        text_element.text = CONTROL_CHARS_RE.sub(" ", text)
        text_element.set(qn("xml:space"), "preserve")
        run.append(text_element)
        hyperlink.append(run)
        paragraph._p.append(hyperlink)

    def _add_math(self, paragraph: Paragraph, tex: str) -> None:
        try:
            math2docx.add_math(paragraph, tex)
        except Exception as exc:
            paragraph.add_run(f"${tex}$")
            self.losses.append(
                make_loss(
                    "math.unsupported",
                    message=f"formula left as text: {str(exc)[:80]}",
                )
            )

    def _add_inlines(
        self,
        paragraph: Paragraph,
        inlines: list[dict[str, Any]],
        *,
        bold: bool = False,
        italic: bool = False,
        strike: bool = False,
        highlight: bool = False,
        superscript: bool = False,
        subscript: bool = False,
        underline: bool = False,
    ) -> None:
        for node in inlines:
            kind = node.get("t")
            content: Any = node.get("c")
            if kind == "Str":
                self._add_run(
                    paragraph,
                    str(content),
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind in {"Space", "SoftBreak"}:
                self._add_run(
                    paragraph,
                    " ",
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "LineBreak":
                paragraph.add_run().add_break()
            elif kind == "Emph":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=bold,
                    italic=True,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "Strong":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=True,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "Strikeout":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=bold,
                    italic=italic,
                    strike=True,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "Underline":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=True,
                )
            elif kind == "Superscript":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=True,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "Subscript":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=True,
                    underline=underline,
                )
            elif kind == "SmallCaps":
                self._add_inlines(
                    paragraph,
                    content,
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "Code":
                self._add_run(
                    paragraph,
                    str(content[1]),
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight,
                    code=True,
                )
            elif kind == "Math":
                self._add_math(paragraph, str(content[1]).strip())
            elif kind == "Link":
                url = str(content[2][0])
                text = plain_inlines(content[1])
                if url.startswith(("http://", "https://", "mailto:")):
                    self._add_hyperlink(paragraph, url, text or url)
                else:
                    self._add_run(paragraph, text or url, bold=bold, italic=italic)
            elif kind == "Span":
                classes = content[0][1]
                self._add_inlines(
                    paragraph,
                    content[1],
                    bold=bold,
                    italic=italic,
                    strike=strike,
                    highlight=highlight or "docmux-mark" in classes,
                    superscript=superscript,
                    subscript=subscript,
                    underline=underline,
                )
            elif kind == "Image":
                self._inline_images.append(node)
            elif kind == "Note":
                note_text = plain_blocks(content)
                if note_text:
                    self._add_footnote_reference(paragraph, note_text)
            elif kind == "RawInline":
                fmt, raw = content[0], content[1]
                if fmt in {"tex", "latex"}:
                    self._add_run(paragraph, str(raw), bold=bold, italic=italic)
                else:
                    self.losses.append(make_loss("html.raw", message=f"raw {fmt} inline dropped"))

    def _add_footnote_reference(self, paragraph: Paragraph, text: str) -> None:
        self.footnotes.append(text)
        footnote_id = len(self.footnotes)
        run = paragraph.add_run()
        r_pr = run._r.get_or_add_rPr()
        vertical = OxmlElement("w:vertAlign")
        vertical.set(qn("w:val"), "superscript")
        r_pr.append(vertical)
        reference = OxmlElement("w:footnoteReference")
        reference.set(qn("w:id"), str(footnote_id))
        run._r.append(reference)

    def _image_width_cm(self, path: Path, width_spec: str | None) -> float:
        if width_spec:
            match = re.fullmatch(r"(\d+(?:\.\d+)?)(cm|mm|in|px|pt)", width_spec.strip())
            if match:
                value = float(match.group(1))
                unit = match.group(2)
                factors = {
                    "cm": 1.0,
                    "mm": 0.1,
                    "in": 2.54,
                    "pt": 2.54 / 72.0,
                    "px": 2.54 / 96.0,
                }
                return value * factors[unit]
        try:
            with PILImage.open(path) as image:
                width_px = image.width
            return min(width_px / 96.0 * 2.54, 15.0)
        except Exception:
            return 15.0

    def _resolve_image(self, src: str) -> Path:
        candidate = Path(src)
        if candidate.is_absolute() and candidate.is_file():
            return candidate
        for base_dir in self.base_dirs:
            path = base_dir / src
            if path.is_file():
                return path
        raise AssetMissing(
            f"image not found: {src}",
            hint="check the path relative to the markdown file or add --asset-path",
        )

    def _add_picture(self, src: str, width_spec: str | None) -> bool:
        path = self._resolve_image(src)
        if path.suffix.lower() not in IMAGE_SUFFIXES:
            self.losses.append(
                make_loss(
                    "images.svg",
                    message=f"image format is not supported in docx: {path.name}",
                )
            )
            return False
        width_cm = self._image_width_cm(path, width_spec)
        paragraph = self.doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Cm(0)
        try:
            paragraph.add_run().add_picture(str(path), width=Cm(width_cm))
        except Exception as exc:
            element = paragraph._p
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)
            self.warnings.append(f"image skipped: {path.name}: {exc}")
            return False
        return True

    def _caption_paragraph(self, kind: str, text: str) -> None:
        word = "Рисунок" if kind == "figure" else "Таблица"
        style = "DocmuxCaptionFigure" if kind == "figure" else "DocmuxCaptionTable"
        match = re.match(CAPTION_PREFIX_RE, text.strip())
        number: int | None = None
        rest = text.strip()
        if match and match.group("word") == word:
            if match.group("number"):
                number = int(match.group("number"))
            rest = match.group("rest").strip()
        if number is not None:
            self.counters[kind] = number
        else:
            self.counters[kind] += 1
            number = self.counters[kind]
        paragraph = self.doc.add_paragraph(style=style)
        suffix = f" — {rest}" if rest else ""
        paragraph.add_run(f"{word} {number}{suffix}")

    def _render_figure(self, node: dict[str, Any], caption_override: str | None = None) -> None:
        attr, alt_inlines, target = node["c"]
        src = str(target[0])
        alt = plain_inlines(alt_inlines).strip()
        width_spec = dict(attr[2]).get("width")
        caption = caption_override if caption_override is not None else alt
        if not self._add_picture(src, width_spec):
            return
        if caption.strip():
            self._caption_paragraph("figure", caption)

    def _render_figure_block(self, block: dict[str, Any]) -> None:
        _, caption, blocks = block["c"]
        caption_text = plain_blocks(caption[1]) if len(caption) > 1 else ""
        for sub in blocks:
            if sub.get("t") in {"Plain", "Para"}:
                for node in sub.get("c") or []:
                    if node.get("t") == "Image":
                        self._render_figure(node, caption_override=caption_text or None)
                        return
        self._render_blocks(blocks)

    def _render_para(self, inlines: list[dict[str, Any]], indent_cm: float | None = None) -> None:
        if len(inlines) == 1 and inlines[0].get("t") == "Math":
            math_type, tex = inlines[0]["c"]
            if math_type.get("t") == "DisplayMath":
                paragraph = self.doc.add_paragraph(style="DocmuxFormula")
                self._add_math(paragraph, str(tex).strip())
                return
        if len(inlines) == 1 and inlines[0].get("t") == "Image":
            self._render_figure(inlines[0])
            return
        paragraph = self.doc.add_paragraph(style="Normal")
        if indent_cm:
            paragraph.paragraph_format.left_indent = Cm(indent_cm)
        self._inline_images = []
        self._add_inlines(paragraph, inlines)
        for node in self._inline_images:
            self._render_figure(node)

    def _render_code(self, block: dict[str, Any]) -> None:
        attr, text = block["c"]
        keyvals = dict(attr[2])
        title = keyvals.get("title")
        if title:
            self.doc.add_paragraph(str(title), style="DocmuxCodeTitle")
        long_lines = 0
        for line in str(text).splitlines() or [""]:
            if len(line) > 100:
                long_lines += 1
            paragraph = self.doc.add_paragraph(style="DocmuxCode")
            run = paragraph.add_run(line.replace("\t", "    ") if line else " ")
            for element in run._r.findall(qn("w:t")):
                element.set(qn("xml:space"), "preserve")
        if long_lines:
            self.losses.append(
                make_loss(
                    "code.long-line",
                    count=long_lines,
                    message="code lines longer than 100 characters",
                )
            )

    def _render_list(self, items: list[Any], *, ordered: bool, level: int) -> None:
        base_name = "List Number" if ordered else "List Bullet"
        style_name = f"{base_name} {level}" if level > 1 else base_name
        try:
            self.doc.styles[style_name]
        except KeyError:
            style_name = base_name
        for item in items:
            first = True
            for block in item:
                kind = block.get("t")
                if kind in {"Para", "Plain"} and first:
                    paragraph = self.doc.add_paragraph(style=style_name)
                    self._inline_images = []
                    self._add_inlines(paragraph, block["c"])
                    for node in self._inline_images:
                        self._render_figure(node)
                    first = False
                elif kind == "BulletList":
                    self._render_list(block["c"], ordered=False, level=level + 1)
                elif kind == "OrderedList":
                    self._render_list(block["c"][1], ordered=True, level=level + 1)
                else:
                    self._render_blocks([block])

    def _render_table(self, block: dict[str, Any], caption_text: str | None) -> None:
        _, caption, colspecs, head, bodies, foot = block["c"]
        ast_caption = plain_blocks(caption[1]) if caption and len(caption) > 1 else ""
        text = caption_text or ast_caption
        if text and text.strip():
            self._caption_paragraph("table", text)
        header_rows = list(head[1])
        body_rows: list[Any] = []
        for body in bodies:
            body_rows.extend(body[2])
            body_rows.extend(body[3])
        footer_rows = list(foot[1])
        rows = [*header_rows, *body_rows, *footer_rows]
        if not rows:
            return
        column_count = max(len(row[1]) for row in rows)
        if not column_count:
            return
        table = self.doc.add_table(rows=len(rows), cols=column_count)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = bool(self.profile["table"]["autofit"])
        _set_table_borders(table, float(self.profile["table"]["border_pt"]))
        header_count = len(header_rows)
        header_bold = bool(self.profile["table"]["header_bold"])
        for row_index, row in enumerate(rows):
            cells = row[1]
            for column_index in range(column_count):
                cell = table.cell(row_index, column_index)
                if column_index >= len(cells):
                    continue
                cell_content = cells[column_index][4]
                is_header = row_index < header_count
                cell_paragraph = cell.paragraphs[0]
                cell_paragraph.style = (
                    "DocmuxTableHeader" if is_header and header_bold else "DocmuxTableText"
                )
                first = True
                for content_block in cell_content:
                    kind = content_block.get("t")
                    if kind in {"Para", "Plain"}:
                        target = cell_paragraph if first else cell.add_paragraph()
                        target.style = cell_paragraph.style
                        self._add_inlines(
                            target,
                            content_block["c"],
                            bold=is_header and header_bold,
                        )
                        first = False
                    elif kind == "CodeBlock":
                        target = cell_paragraph if first else cell.add_paragraph()
                        target.style = cell_paragraph.style
                        target.add_run(str(content_block["c"][1]))
                        first = False
                    else:
                        text_block = plain_blocks([content_block])
                        if text_block:
                            target = cell_paragraph if first else cell.add_paragraph()
                            target.style = cell_paragraph.style
                            target.add_run(text_block)
                            first = False
        if header_count and bool(self.profile["table"]["repeat_header"]):
            for row_index in range(header_count):
                _set_repeat_header(table.rows[row_index])

    def _render_blocks(self, blocks: list[dict[str, Any]], *, quote: bool = False) -> None:
        index = 0
        indent = 1.27 if quote else None
        while index < len(blocks):
            block = blocks[index]
            kind = block.get("t")
            content: Any = block.get("c")
            if kind == "Para" and index + 1 < len(blocks) and blocks[index + 1].get("t") == "Table":
                text = plain_inlines(content).strip()
                if text.startswith("Таблица"):
                    self._render_table(blocks[index + 1], caption_text=text)
                    index += 2
                    continue
            if kind in {"Para", "Plain"}:
                self._render_para(content, indent_cm=indent)
            elif kind == "Header":
                level = min(int(content[0]), 3)
                paragraph = self.doc.add_paragraph(style=f"Heading {level}")
                self._add_inlines(paragraph, content[2])
            elif kind == "CodeBlock":
                self._render_code(block)
            elif kind == "Table":
                self._render_table(block, caption_text=None)
            elif kind == "Figure":
                self._render_figure_block(block)
            elif kind == "BulletList":
                self._render_list(content, ordered=False, level=1)
            elif kind == "OrderedList":
                self._render_list(content[1], ordered=True, level=1)
            elif kind == "BlockQuote":
                self._render_blocks(content, quote=True)
            elif kind == "Div":
                self._render_blocks(content[1], quote=quote)
            elif kind == "RawBlock":
                fmt, raw = content[0], content[1]
                if fmt in {"tex", "latex"}:
                    paragraph = self.doc.add_paragraph(style="Normal")
                    if indent:
                        paragraph.paragraph_format.left_indent = Cm(indent)
                    paragraph.add_run(str(raw))
                else:
                    self.losses.append(make_loss("html.raw", message=f"raw {fmt} block dropped"))
            elif kind in {"HorizontalRule", "Null"}:
                pass
            else:
                self.warnings.append(f"unsupported block: {kind}")
            index += 1

    def render(self, blocks: list[dict[str, Any]]) -> Any:
        self._render_blocks(blocks)
        return self.doc

    def save(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        if self.footnotes:
            _attach_footnotes(self.doc, self.footnotes)
        temp_path = path.with_name(path.name + ".tmp")
        self.doc.save(str(temp_path))
        temp_path.replace(path)


def make_writer(
    profile: dict[str, Any],
    base_dirs: list[Path],
    metadata: dict[str, str] | None = None,
) -> DocxWriter:
    if "page" not in profile or "fonts" not in profile:
        raise DocmuxError("profile is missing required sections")
    return DocxWriter(profile, base_dirs, metadata)
