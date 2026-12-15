from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document as DocxDocument
from docx.enum.text import WD_COLOR_INDEX
from PIL import Image

from docmux import create
from docmux.api import create as api_create
from docmux.cli import main
from docmux.errors import AssetMissing, DocmuxError
from docmux.exit_codes import ExitCode

SAMPLE_MD = """---
title: Лабораторная работа № 1
---

# Лабораторная работа № 1

## Цель работы

Освоить **методы** и *подходы*, см. `код` и формулу $E = mc^2$.

Таблица 1 — Данные

| A | B |
|---|---|
| 1 | 2 |

![Схема](assets/plot.png){width=10cm}

$$
y = ax + b
$$

``` {.python title="lab6.py"}
print("hello")
```

- пункт один
- пункт два

> цитата
"""


def omath_count(document: DocxDocument) -> int:
    ns = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
    return len(document.element.body.findall(f".//{ns}"))


def make_plot(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (120, 80), (40, 90, 180)).save(path)
    return path


def test_create_docx_basic(tmp_path: Path) -> None:
    make_plot(tmp_path / "assets" / "plot.png")
    source = tmp_path / "report.md"
    source.write_text(SAMPLE_MD, encoding="utf-8")

    result = create(source)

    docx_path = tmp_path / "report.docx"
    assert result.path == docx_path
    assert result.format == "docx"
    assert docx_path.is_file()
    assert result.stats["headings"] == 2
    assert result.stats["tables"] == 1
    assert result.stats["images"] == 1
    assert result.stats["equations"] == 2

    document = DocxDocument(str(docx_path))
    section = document.sections[0]
    assert round(section.left_margin.cm, 1) == 2.5
    assert round(section.right_margin.cm, 1) == 1.0
    assert round(section.top_margin.cm, 1) == 2.0
    assert round(section.bottom_margin.cm, 1) == 2.0
    assert document.styles["Normal"].font.name == "Times New Roman"
    assert document.styles["Normal"].font.size.pt == 12
    assert document.styles["Heading 1"].font.size.pt == 16
    assert document.styles["Heading 2"].font.size.pt == 14
    assert document.styles["Heading 3"].font.size.pt == 13

    by_style: dict[str, list[str]] = {}
    for paragraph in document.paragraphs:
        by_style.setdefault(paragraph.style.name, []).append(paragraph.text)

    assert "Лабораторная работа № 1" in by_style["Heading 1"]
    assert "Цель работы" in by_style["Heading 2"]
    assert "Таблица 1 — Данные" in by_style["DocmuxCaptionTable"]
    assert "Рисунок 1 — Схема" in by_style["DocmuxCaptionFigure"]
    assert "lab6.py" in by_style["DocmuxCodeTitle"]
    assert 'print("hello")' in by_style["DocmuxCode"]
    assert "пункт один" in by_style["List Bullet"]
    assert any("Освоить методы и подходы" in text for text in by_style["Normal"])
    assert omath_count(document) >= 2
    assert len(document.tables) == 1
    assert document.tables[0].cell(0, 0).text == "A"
    assert len(document.inline_shapes) == 1
    assert round(document.inline_shapes[0].width.cm, 1) == 10.0
    xml = document.element.xml
    assert "tblBorders" in xml
    assert 'w:sz="4"' in xml


def test_create_refuses_overwrite(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Заголовок\n\nТекст.\n", encoding="utf-8")
    create(source)
    with pytest.raises(DocmuxError, match="already exists"):
        create(source)
    result = api_create(source, force=True)
    assert result.path.is_file()


def test_create_missing_image(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\n![Схема](assets/missing.png)\n", encoding="utf-8")
    with pytest.raises(AssetMissing, match="missing.png"):
        create(source)
    assert not (tmp_path / "note.docx").exists()


def test_create_obsidian_preprocessing(tmp_path: Path) -> None:
    make_plot(tmp_path / "assets" / "pic.png")
    source = tmp_path / "note.md"
    source.write_text(
        "# Заметка\n\n"
        "См. [[Другая заметка|алиас]] и [[Простая]].\n\n"
        "%%скрытый комментарий%%\n\n"
        "> [!note] Заголовок врезки\n\n"
        "==важно== и ^block-id\n\n"
        "![[pic.png|120]]\n\n"
        "#### Малый раздел\n",
        encoding="utf-8",
    )
    result = create(source)
    document = DocxDocument(str(result.path))
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    assert "алиас" in text
    assert "Простая" in text
    assert "[[Другая" not in text
    assert "скрытый" not in text
    assert "Заголовок врезки" in text
    assert "^block-id" not in text
    assert len(document.inline_shapes) == 1
    assert document.inline_shapes[0].width.cm == pytest.approx(3.175, abs=0.01)
    assert any(
        p.style.name == "Heading 3" and p.text == "Малый раздел" for p in document.paragraphs
    )

    highlighted = [
        run for paragraph in document.paragraphs for run in paragraph.runs if run.text == "важно"
    ]
    assert highlighted
    assert highlighted[0].font.highlight_color == WD_COLOR_INDEX.YELLOW

    codes = {loss.code for loss in result.losses}
    assert {"links.wikilink", "obsidian.comment", "obsidian.callout"} <= codes
    assert "dialect.heading-level" in codes


def test_create_gfm_dialect_keeps_wikilinks(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("См. [[Заметка]].\n", encoding="utf-8")
    result = create(source, dialect="gfm")
    document = DocxDocument(str(result.path))
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    assert "[[Заметка]]" in text


def test_create_typography(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("Текст -- с дефисом - и , запятой.\n", encoding="utf-8")
    result = create(source, typography=True)
    document = DocxDocument(str(result.path))
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    assert "Текст — с дефисом — и, запятой." in text


def test_create_metadata(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\nТекст.\n", encoding="utf-8")
    result = create(source, metadata={"title": "Название", "author": "Автор"})
    document = DocxDocument(str(result.path))
    assert document.core_properties.title == "Название"
    assert document.core_properties.author == "Автор"


def test_create_html(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\nТекст с $x^2$.\n", encoding="utf-8")
    result = create(source, to="html", out=tmp_path / "note.html")
    assert result.format == "html"
    html = result.path.read_text(encoding="utf-8")
    assert "Тема" in html
    assert "<math" in html


def test_create_footnotes(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text(
        "# Тема\n\nТекст со сноской[^1] и ещё одной[^2].\n\n"
        "[^1]: Пояснение к тексту.\n\n[^2]: Второе пояснение.\n",
        encoding="utf-8",
    )
    result = create(source)
    assert "build.footnotes" not in {loss.code for loss in result.losses}
    with zipfile.ZipFile(result.path) as archive:
        names = archive.namelist()
        assert "word/footnotes.xml" in names
        footnotes = archive.read("word/footnotes.xml").decode("utf-8")
        document_xml = archive.read("word/document.xml").decode("utf-8")
    assert "Пояснение к тексту." in footnotes
    assert "Второе пояснение." in footnotes
    assert 'w:footnoteReference w:id="1"' in document_xml
    assert 'w:footnoteReference w:id="2"' in document_xml
    text = "\n".join(p.text for p in DocxDocument(str(result.path)).paragraphs)
    assert "Пояснение" not in text


def test_create_strips_control_characters(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\nТекст\x0bдальше.\n", encoding="utf-8")
    result = create(source)
    text = "\n".join(p.text for p in DocxDocument(str(result.path)).paragraphs)
    assert "Текст дальше." in text


def test_create_pdf_direct(tmp_path: Path) -> None:
    from docmux.deps import find_browser

    if find_browser() is None:
        pytest.skip("no browser available")
    source = tmp_path / "note.md"
    source.write_text(
        "# Тема\n\nТекст с формулой $x^2$.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n",
        encoding="utf-8",
    )
    result = create(source, to="pdf", out=tmp_path / "note.pdf")
    assert result.format == "pdf"
    assert result.path.is_file()
    assert result.path.read_bytes().startswith(b"%PDF")
    from pypdf import PdfReader

    reader = PdfReader(str(result.path))
    assert len(reader.pages) >= 1


def test_create_pdf_unknown_engine(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n", encoding="utf-8")
    with pytest.raises(DocmuxError, match="unknown pdf engine"):
        create(source, to="pdf", out=tmp_path / "note.pdf", pdf_engine="bogus")


def test_create_pdf_via_word(tmp_path: Path) -> None:
    if sys.platform != "win32":
        pytest.skip("Word export is Windows only")
    from docmux.deps import _has_word

    if not _has_word():
        pytest.skip("Microsoft Word is not installed")
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\nТекст.\n", encoding="utf-8")
    out = tmp_path / "note.pdf"
    result = create(
        source,
        to="pdf",
        out=out,
        pdf_engine="docx",
        keep_docx=True,
    )
    assert result.path == out
    assert out.read_bytes().startswith(b"%PDF")
    assert out.with_suffix(".docx").is_file()


def test_create_profile_override(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\nТекст.\n", encoding="utf-8")
    profile = tmp_path / "custom.toml"
    profile.write_text("[page]\nmargin_left_cm = 3.0\n", encoding="utf-8")
    result = create(source, out=tmp_path / "custom.docx", profile=str(profile))
    document = DocxDocument(str(result.path))
    assert round(document.sections[0].left_margin.cm, 1) == 3.0
    assert round(document.sections[0].right_margin.cm, 1) == 1.0


def test_create_unknown_profile_key(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n", encoding="utf-8")
    profile = tmp_path / "custom.toml"
    profile.write_text("[page]\nmargin_left_cm = 3.0\nextra_key = 1\n", encoding="utf-8")
    with pytest.raises(DocmuxError, match="unknown profile key"):
        create(source, out=tmp_path / "custom.docx", profile=str(profile))


def test_create_converts_html_table_with_spans(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text(
        "# Таблица\n\n"
        '<table><tr><th rowspan="2">A</th><th colspan="2">B</th></tr>'
        "<tr><td>1</td><td>2</td></tr></table>\n",
        encoding="utf-8",
    )
    result = create(source)
    document = DocxDocument(str(result.path))
    assert len(document.tables) == 1
    table = document.tables[0]
    assert table.cell(0, 0).text == "A"
    assert table.cell(0, 1).text == "B"
    assert table.cell(1, 1).text == "1"
    assert table.cell(1, 2).text == "2"
    assert "html.raw" not in {loss.code for loss in result.losses}


def test_create_math_error_left_as_text(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("Формула $\\frac{1}$.\n", encoding="utf-8")
    result = create(source)
    assert any(loss.code == "math.unsupported" for loss in result.losses)


def test_cli_create_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Тема\n\nТекст.\n", encoding="utf-8")
    out = tmp_path / "note.docx"
    code = main(["create", str(source), "-o", str(out), "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "create"
    assert payload["ok"] is True
    assert Path(payload["result"]["out"]) == out
    assert out.is_file()
