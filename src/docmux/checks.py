from __future__ import annotations

import hashlib
import json
import posixpath
import re
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from urllib.parse import unquote

from docx import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from lxml import etree

from docmux.build.profile import load_profile
from docmux.contracts import MANIFEST_SCHEMA
from docmux.dispatch import detect_format
from docmux.errors import DocmuxError, UnsupportedFormat

IMAGE_LINK_RE = re.compile(r"!\[[^\]]*\]\(([^)]+)\)")
ABSOLUTE_PATH_RE = re.compile(r"^(?:/|[A-Za-z]:[\\/])")
HEADING_RE = re.compile(r"^(#{1,6})\s+")
CAPTION_NUMBER_RE = re.compile(r"^(Рисунок|Таблица)\s+(\d+)\b")
RELATIONSHIP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
EDGES = ("top", "left", "bottom", "right", "insideH", "insideV")
LEVEL_NAMES = ("integrity", "dialect", "format")


@dataclass(frozen=True)
class Finding:
    rule: str
    severity: str
    where: str | None = None
    message: str = ""
    hint: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "rule": self.rule,
            "severity": self.severity,
            "where": self.where,
            "message": self.message,
            "hint": self.hint,
        }


@dataclass
class CheckReport:
    target: str
    level: str
    findings: list[Finding] = field(default_factory=list)
    checked: dict[str, Any] = field(default_factory=dict)

    @property
    def errors(self) -> int:
        return sum(1 for item in self.findings if item.severity == "error")

    @property
    def warnings(self) -> int:
        return sum(1 for item in self.findings if item.severity == "warning")

    @property
    def infos(self) -> int:
        return sum(1 for item in self.findings if item.severity == "info")

    @property
    def ok(self) -> bool:
        return self.errors == 0

    def to_dict(self, max_findings: int | None = None) -> dict[str, Any]:
        findings = self.findings
        if max_findings is not None:
            findings = findings[:max_findings]
        return {
            "schema": "docmux/check/1",
            "target": self.target,
            "level": self.level,
            "ok": self.ok,
            "summary": {
                "errors": self.errors,
                "warnings": self.warnings,
                "info": self.infos,
            },
            "findings": [item.to_dict() for item in findings],
            "checked": self.checked,
        }


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _split_table_row(line: str) -> list[str]:
    body = line.strip()
    if body.startswith("|"):
        body = body[1:]
    if body.endswith("|"):
        body = body[:-1]
    placeholder = "\x00"
    body = body.replace("\\|", placeholder)
    return [cell.replace(placeholder, "\\|").strip() for cell in body.split("|")]


def _check_md_text(
    text: str,
    base_dir: Path,
    findings: list[Finding],
) -> None:
    lines = text.splitlines()
    in_code = False
    table_rows: list[tuple[int, list[str]]] = []
    previous_level = 0

    def flush_table() -> None:
        if len(table_rows) >= 2:
            widths = {len(cells) for _, cells in table_rows}
            if len(widths) > 1:
                findings.append(
                    Finding(
                        "md.table.shape",
                        "warning",
                        where=f"line {table_rows[0][0]}",
                        message=f"table rows have different column counts: {sorted(widths)}",
                    )
                )
        table_rows.clear()

    for number, line in enumerate(lines, start=1):
        stripped = line.strip()
        if stripped.startswith("```"):
            flush_table()
            in_code = not in_code
            continue
        if in_code:
            continue
        if stripped.startswith("|") and stripped.endswith("|"):
            table_rows.append((number, _split_table_row(stripped)))
            continue
        flush_table()

        cleaned = line.replace("$$", "").replace("\\$", "")
        if cleaned.count("$") % 2 != 0 or "\\(" in line or "\\)" in line:
            findings.append(
                Finding(
                    "md.math.delimiter",
                    "warning",
                    where=f"line {number}",
                    message="unbalanced or unsupported math delimiters; use $...$ or $$...$$",
                )
            )

        heading = HEADING_RE.match(stripped)
        if heading:
            level = len(heading.group(1))
            if previous_level and level > previous_level + 1:
                findings.append(
                    Finding(
                        "md.heading.skip",
                        "warning",
                        where=f"line {number}",
                        message=f"heading level {level} follows level {previous_level}",
                    )
                )
            previous_level = level

        for match in IMAGE_LINK_RE.finditer(line):
            raw = match.group(1).strip()
            if not raw or raw.startswith(("http://", "https://", "data:")):
                continue
            target = unquote(raw)
            if ABSOLUTE_PATH_RE.match(target):
                findings.append(
                    Finding(
                        "md.path.absolute",
                        "error",
                        where=f"line {number}",
                        message=f"absolute image path is not allowed: {target}",
                    )
                )
                continue
            if not (base_dir / target).is_file():
                findings.append(
                    Finding(
                        "md.asset.missing",
                        "error",
                        where=f"line {number}",
                        message=f"image file not found: {target}",
                    )
                )
    flush_table()


def _check_md_file(path: Path, findings: list[Finding]) -> None:
    try:
        text = path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        findings.append(
            Finding(
                "md.encoding",
                "error",
                where=path.name,
                message=f"cannot read markdown as UTF-8: {exc}",
            )
        )
        return
    _check_md_text(text, path.parent, findings)


def _check_integrity_docx(path: Path, findings: list[Finding]) -> None:
    try:
        archive = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        findings.append(
            Finding(
                "zip.integrity",
                "error",
                where=path.name,
                message="not a valid zip archive",
            )
        )
        return

    with archive:
        names = set(archive.namelist())
        for required in ("[Content_Types].xml", "_rels/.rels", "word/document.xml"):
            if required not in names:
                findings.append(
                    Finding(
                        "zip.integrity",
                        "error",
                        where=required,
                        message="required package part is missing",
                    )
                )

        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        xml_docs: dict[str, Any] = {}
        for name in sorted(names):
            if not name.endswith((".xml", ".rels")):
                continue
            try:
                xml_docs[name] = etree.fromstring(archive.read(name), parser)
            except etree.XMLSyntaxError as exc:
                findings.append(
                    Finding(
                        "xml.wellformed",
                        "error",
                        where=name,
                        message=str(exc)[:160],
                    )
                )

        rels_by_part: dict[str, set[str]] = {}
        for name, root in xml_docs.items():
            if not name.endswith(".rels"):
                continue
            directory, _, rel_file = name.rpartition("/")
            if directory.endswith("_rels"):
                parent = directory[: -len("_rels")].rstrip("/")
            else:
                parent = directory
            source_part = f"{parent}/{rel_file[:-5]}" if parent else rel_file[:-5]
            base = posixpath.dirname(source_part)
            identifiers: set[str] = set()
            for element in root.iter():
                if not isinstance(element.tag, str) or not element.tag.endswith("Relationship"):
                    continue
                rel_id = element.get("Id")
                target = element.get("Target")
                if rel_id:
                    identifiers.add(rel_id)
                if not target or element.get("TargetMode") == "External":
                    continue
                if target.startswith("/"):
                    resolved = target.lstrip("/")
                else:
                    resolved = posixpath.normpath(posixpath.join(base, target))
                if resolved not in names:
                    findings.append(
                        Finding(
                            "rels.broken",
                            "error",
                            where=name,
                            message=f"relationship target is missing: {target}",
                        )
                    )
            rels_by_part[source_part] = identifiers

        document_root = xml_docs.get("word/document.xml")
        if document_root is not None:
            known_ids = rels_by_part.get("word/document.xml", set())
            embeds = {
                element.get(f"{{{RELATIONSHIP_NS}}}embed")
                for element in document_root.iter()
                if element.get(f"{{{RELATIONSHIP_NS}}}embed")
            }
            for rel_id in sorted(embeds - known_ids):
                findings.append(
                    Finding(
                        "media.missing",
                        "error",
                        where="word/document.xml",
                        message=f"image relationship is not defined: {rel_id}",
                    )
                )

    try:
        document = DocxDocument(str(path))
    except Exception:
        return
    has_text = any(paragraph.text.strip() for paragraph in document.paragraphs)
    if not has_text and not document.tables:
        findings.append(
            Finding(
                "doc.empty",
                "warning",
                where=path.name,
                message="document has no text and no tables",
            )
        )


def _has_cell_shading(table: Any) -> bool:
    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.tcPr
            if tc_pr is not None and tc_pr.find(qn("w:shd")) is not None:
                return True
    return False


def _table_borders_ok(table: Any, expected_sz: str) -> bool:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        return False
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        return False
    for edge in EDGES:
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            return False
        if element.get(qn("w:val")) != "single":
            return False
        if element.get(qn("w:sz")) != expected_sz:
            return False
    return True


def _check_format_docx(path: Path, profile: dict[str, Any], findings: list[Finding]) -> int:
    try:
        document = DocxDocument(str(path))
    except Exception:
        return 0
    rules = 0
    page = profile["page"]
    sizes = profile["sizes"]
    fonts = profile["fonts"]
    caption = profile["caption"]
    table_profile = profile["table"]
    body_font = str(fonts["body"])
    body_size = float(sizes["body_pt"])

    expected_margins = {
        "left": float(page["margin_left_cm"]),
        "right": float(page["margin_right_cm"]),
        "top": float(page["margin_top_cm"]),
        "bottom": float(page["margin_bottom_cm"]),
    }
    for index, section in enumerate(document.sections, start=1):
        rules += 1
        width_cm = section.page_width.cm if section.page_width is not None else 0.0
        height_cm = section.page_height.cm if section.page_height is not None else 0.0
        if round(width_cm, 1) != 21.0 or round(height_cm, 1) != 29.7:
            findings.append(
                Finding(
                    "fmt.page.size",
                    "error",
                    where=f"section {index}",
                    message=f"page size {width_cm:.1f}x{height_cm:.1f} cm, expected 21.0x29.7",
                )
            )
        for name, expected in expected_margins.items():
            actual = getattr(section, f"{name}_margin").cm
            if abs(actual - expected) > 0.05:
                findings.append(
                    Finding(
                        "fmt.page.margins",
                        "error",
                        where=f"section {index}",
                        message=f"{name} margin {actual:.2f} cm, expected {expected:g} cm",
                        hint="fix with: docmux edit ... --margins left/top/right/bottom",
                    )
                )
        rules += len(expected_margins)

    normal = document.styles["Normal"]
    normal_size = normal.font.size.pt if normal.font.size is not None else None
    if normal.font.name != body_font or normal_size is None or abs(normal_size - body_size) > 0.01:
        findings.append(
            Finding(
                "fmt.font.body",
                "error",
                where="Normal",
                message=(
                    f"body font {normal.font.name} {normal_size}, "
                    f"expected {body_font} {body_size:g} pt"
                ),
            )
        )
    rules += 1

    for style_name, key in (
        ("Heading 1", "h1_pt"),
        ("Heading 2", "h2_pt"),
        ("Heading 3", "h3_pt"),
    ):
        expected = float(sizes[key])
        style = document.styles[style_name]
        actual = style.font.size.pt if style.font.size is not None else None
        if actual is None or abs(actual - expected) > 0.01:
            findings.append(
                Finding(
                    "fmt.font.heading",
                    "error",
                    where=style_name,
                    message=f"size {actual}, expected {expected:g} pt",
                )
            )
        rules += 1

    caption_italic = bool(caption["italic"])
    caption_color = str(caption["color"]).lstrip("#").upper()
    try:
        caption_base = document.styles["DocmuxCaption"]
    except KeyError:
        caption_base = None
    caption_children: list[tuple[str, Any, Any]] = []
    for style_name, expected_align in (
        ("DocmuxCaptionFigure", WD_ALIGN_PARAGRAPH.CENTER),
        ("DocmuxCaptionTable", WD_ALIGN_PARAGRAPH.LEFT),
    ):
        try:
            style = document.styles[style_name]
        except KeyError:
            continue
        caption_children.append((style_name, style, expected_align))

    def check_caption_font(style_name: str, style: Any) -> None:
        nonlocal rules
        rules += 2
        if bool(style.font.italic) != caption_italic:
            findings.append(
                Finding(
                    "fmt.caption.italic",
                    "warning",
                    where=style_name,
                    message="caption style must be italic"
                    if caption_italic
                    else "caption style must not be italic",
                )
            )
        color = style.font.color
        actual_color = str(color.rgb).upper() if color is not None and color.rgb is not None else ""
        if actual_color != caption_color:
            findings.append(
                Finding(
                    "fmt.caption.color",
                    "warning",
                    where=style_name,
                    message=f"caption color {actual_color or 'none'}, expected {caption_color}",
                )
            )

    if caption_base is not None:
        check_caption_font("DocmuxCaption", caption_base)
    else:
        for child_name, child_style, _ in caption_children:
            check_caption_font(child_name, child_style)
    for style_name, style, expected_align in caption_children:
        rules += 1
        if style.paragraph_format.alignment != expected_align:
            findings.append(
                Finding(
                    "fmt.caption.align",
                    "warning",
                    where=style_name,
                    message="caption alignment does not match the profile",
                )
            )

    counters = {"Рисунок": 0, "Таблица": 0}
    for paragraph in document.paragraphs:
        match = CAPTION_NUMBER_RE.match(paragraph.text.strip())
        if not match:
            continue
        word = match.group(1)
        number = int(match.group(2))
        if number != counters[word] + 1:
            findings.append(
                Finding(
                    "fmt.caption.numbering",
                    "warning",
                    where=paragraph.text.strip()[:60],
                    message=f"{word} {number} is out of sequence, expected {counters[word] + 1}",
                )
            )
        counters[word] = number
    rules += 1

    expected_border = str(int(round(float(table_profile["border_pt"]) * 8)))
    for index, table in enumerate(document.tables, start=1):
        rules += 3
        if not _table_borders_ok(table, expected_border):
            findings.append(
                Finding(
                    "tbl.border",
                    "warning",
                    where=f"table {index}",
                    message=f"table borders must be {table_profile['border_pt']} pt",
                )
            )
        if _has_cell_shading(table):
            findings.append(
                Finding(
                    "tbl.shading",
                    "warning",
                    where=f"table {index}",
                    message="table cell shading is not allowed",
                )
            )
        if bool(table_profile["header_bold"]) and table.rows:
            runs = [
                run
                for paragraph in table.rows[0].cells[0].paragraphs
                for run in paragraph.runs
                if run.text.strip()
            ]
            if runs and not all(run.bold for run in runs):
                findings.append(
                    Finding(
                        "tbl.header",
                        "warning",
                        where=f"table {index}",
                        message="header row is not bold",
                    )
                )

    try:
        code_style = document.styles["DocmuxCode"]
    except KeyError:
        code_style = None
    if code_style is not None:
        rules += 1
        code_size = code_style.font.size.pt if code_style.font.size is not None else None
        code_name = code_style.font.name
        if (
            code_name != fonts["code"]
            or code_size is None
            or abs(code_size - float(sizes["code_pt"])) > 0.01
        ):
            findings.append(
                Finding(
                    "code.font",
                    "warning",
                    where="DocmuxCode",
                    message=(
                        f"code style {code_name} {code_size}, "
                        f"expected {fonts['code']} {sizes['code_pt']} pt"
                    ),
                )
            )

    if not bool(profile["toc"]["enabled"]):
        rules += 1
        for element in document.element.iter(qn("w:instrText")):
            if "TOC" in (element.text or "").upper():
                findings.append(
                    Finding(
                        "doc.toc",
                        "error",
                        where="document",
                        message="table of contents is not allowed by the profile",
                    )
                )
                break
        for element in document.element.iter(qn("w:fldSimple")):
            if "TOC" in (element.get(qn("w:instr")) or "").upper():
                findings.append(
                    Finding(
                        "doc.toc",
                        "error",
                        where="document",
                        message="table of contents is not allowed by the profile",
                    )
                )
                break

    if not bool(page["numbers"]):
        rules += 1
        for part in document.part.package.parts:
            name = str(part.partname)
            if not (name.startswith("/word/footer") or name.startswith("/word/header")):
                continue
            blob = part.blob.decode("utf-8", errors="ignore")
            if re.search(r"\bPAGE\b", blob):
                findings.append(
                    Finding(
                        "doc.pagenums",
                        "error",
                        where=name.lstrip("/"),
                        message="page numbers are not allowed by the profile",
                    )
                )
    return rules


def _want(levels: set[str] | None, level: str) -> bool:
    return levels is None or level in levels


def _check_hub(directory: Path, levels: set[str] | None, findings: list[Finding]) -> None:
    manifest_path = directory / "manifest.json"
    manifest: dict[str, Any] | None = None
    if _want(levels, "integrity"):
        try:
            loaded = json.loads(manifest_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                manifest = loaded
        except (OSError, json.JSONDecodeError):
            manifest = None
        if manifest is None:
            findings.append(
                Finding(
                    "hub.manifest",
                    "error",
                    where="manifest.json",
                    message="manifest is missing or invalid JSON",
                )
            )
        else:
            if manifest.get("schema") != MANIFEST_SCHEMA:
                findings.append(
                    Finding(
                        "hub.manifest",
                        "error",
                        where="manifest.json",
                        message=f"unexpected manifest schema: {manifest.get('schema')}",
                    )
                )
            output = manifest.get("output") or {}
            md_name = output.get("md")
            md_path = directory / str(md_name) if md_name else None
            if md_path is None or not md_path.is_file():
                findings.append(
                    Finding(
                        "hub.md",
                        "error",
                        where="manifest.json",
                        message="markdown file listed in manifest is missing",
                    )
                )
            elif output.get("md_sha256") and _sha256(md_path) != output.get("md_sha256"):
                findings.append(
                    Finding(
                        "hub.hash",
                        "error",
                        where=str(md_name),
                        message="markdown hash differs from manifest",
                    )
                )
            hashes = output.get("assets_sha256") or {}
            for item in output.get("assets") or []:
                rel = str(item)
                asset_path = directory / rel
                if not asset_path.is_file():
                    findings.append(
                        Finding(
                            "hub.asset",
                            "error",
                            where=rel,
                            message="asset listed in manifest is missing",
                        )
                    )
                elif hashes.get(rel) and _sha256(asset_path) != hashes.get(rel):
                    findings.append(
                        Finding(
                            "hub.hash",
                            "error",
                            where=rel,
                            message="asset hash differs from manifest",
                        )
                    )

    if _want(levels, "dialect"):
        md_file: Path | None = None
        if manifest is not None:
            md_name = (manifest.get("output") or {}).get("md")
            if isinstance(md_name, str) and (directory / md_name).is_file():
                md_file = directory / md_name
        if md_file is None:
            candidates = sorted(directory.glob("*.md"))
            if len(candidates) == 1:
                md_file = candidates[0]
        if md_file is None:
            findings.append(
                Finding(
                    "hub.md",
                    "error",
                    where=str(directory),
                    message="no markdown file found in hub",
                )
            )
        else:
            _check_md_file(md_file, findings)


def check_target(
    target: str | Path,
    *,
    only: Sequence[str] | None = None,
    profile: str | None = None,
    max_findings: int = 100,
    warnings_as_errors: bool = False,
) -> CheckReport:
    del max_findings, warnings_as_errors
    path = Path(target).expanduser().resolve()
    if not path.exists():
        raise DocmuxError(f"check target not found: {target}", hint="check the path")
    levels: set[str] | None = set(only) if only is not None else None
    findings: list[Finding] = []
    checked: dict[str, Any] = {}

    if path.is_dir():
        effective = levels or {"integrity", "dialect"}
        _check_hub(path, effective, findings)
        report = CheckReport(
            target=str(path),
            level=",".join(sorted(effective)),
            findings=findings,
            checked={"levels": sorted(effective)},
        )
        return report

    fmt = detect_format(path)
    if fmt == "md":
        if _want(levels, "dialect"):
            _check_md_file(path, findings)
            md_used = ["dialect"]
        else:
            md_used = sorted(levels or {"dialect"})
        return CheckReport(
            target=str(path),
            level=",".join(md_used),
            findings=findings,
            checked={"format": "md"},
        )

    if fmt != "docx":
        raise UnsupportedFormat(f"check supports docx, md and hub directories; got {fmt}")

    used: list[str] = []
    if _want(levels, "integrity"):
        _check_integrity_docx(path, findings)
        used.append("integrity")
    format_requested = (levels is not None and "format" in levels) or (
        levels is None and profile is not None
    )
    if format_requested:
        loaded = load_profile(profile or "report")
        rules = _check_format_docx(path, loaded, findings)
        used.append("format")
        checked["profile"] = profile or "report"
        checked["format_rules"] = rules
    return CheckReport(
        target=str(path),
        level=",".join(used) or "integrity",
        findings=findings,
        checked=checked,
    )
