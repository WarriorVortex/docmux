from __future__ import annotations

import json
import shutil
from pathlib import Path

import pytest
from docx import Document as DocxDocument
from PIL import Image

from docmux import create, edit, inspect_docx
from docmux.cli import main
from docmux.errors import DocmuxError, UnsupportedFormat, ValidationFailed
from docmux.exit_codes import ExitCode

SAMPLE_MD = """# Проверка

## Раздел

Текст для замены.

Таблица 1 — Данные

| A | B |
|---|---|
| 1 | 2 |

![Схема](assets/pic.png){width=6cm}
"""


def make_docx(tmp_path: Path, name: str = "source.docx") -> Path:
    assets = tmp_path / "assets"
    assets.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (120, 80), (30, 120, 200)).save(assets / "pic.png")
    source = tmp_path / "source.md"
    source.write_text(SAMPLE_MD, encoding="utf-8")
    return create(source, out=tmp_path / name).path


def test_edit_margins_to_new_file(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    result = edit(source, out=out, margins=(2.0, 2.0, 2.0, 2.0))
    assert result.path == out
    assert out.is_file()
    assert any("margins" in item for item in result.stats["plan"])

    original = DocxDocument(str(source)).sections[0]
    assert round(original.left_margin.cm, 1) == 2.5
    edited = DocxDocument(str(out)).sections[0]
    assert round(edited.left_margin.cm, 1) == 2.0
    assert round(edited.right_margin.cm, 1) == 2.0
    assert round(edited.top_margin.cm, 1) == 2.0
    assert round(edited.bottom_margin.cm, 1) == 2.0


def test_edit_image_width_keeps_ratio(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    edit(source, out=out, image_width=[(1, "3cm")])
    data = inspect_docx(out, view="media")
    image = data["images"][0]
    assert image["width_cm"] == 3.0
    assert image["height_cm"] == pytest.approx(2.0, abs=0.05)


def test_edit_table_borders_and_repeat_header(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    first = tmp_path / "first.docx"
    edit(
        source,
        out=first,
        table_borders=[("all", 1.0)],
        repeat_header=[(1, True)],
    )
    tables = inspect_docx(first, view="tables")["tables"]
    assert tables[0]["borders_pt"]["top"] == 1.0
    assert tables[0]["header_repeat"] is True

    second = tmp_path / "second.docx"
    edit(
        first,
        out=second,
        table_borders=[(1, 0.5)],
        repeat_header=[(1, False)],
    )
    tables = inspect_docx(second, view="tables")["tables"]
    assert tables[0]["borders_pt"]["insideV"] == 0.5
    assert tables[0]["header_repeat"] is False


def test_edit_replace_text_across_runs(tmp_path: Path) -> None:
    document = DocxDocument()
    paragraph = document.add_paragraph()
    paragraph.add_run("При")
    paragraph.add_run("вет").bold = True
    paragraph.add_run(" мир")
    source = tmp_path / "runs.docx"
    document.save(str(source))

    out = tmp_path / "out.docx"
    edit(source, out=out, replace=[("Привет", "Пока")])
    text = "\n".join(p.text for p in DocxDocument(str(out)).paragraphs)
    assert "Пока мир" in text


def test_edit_replace_text_spans_many_runs(tmp_path: Path) -> None:
    document = DocxDocument()
    paragraph = document.add_paragraph()
    for chunk in ("A", "B", "C", "D"):
        paragraph.add_run(chunk)
    source = tmp_path / "runs.docx"
    document.save(str(source))

    out = tmp_path / "out.docx"
    edit(source, out=out, replace=[("ABCD", "X")])
    text = "\n".join(p.text for p in DocxDocument(str(out)).paragraphs)
    assert "X" in text
    assert "ABCD" not in text


def test_edit_replace_not_found(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    with pytest.raises(DocmuxError, match="text not found"):
        edit(source, out=tmp_path / "out.docx", replace=[("нет такого", "X")])


def test_edit_font_style(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    edit(source, out=out, font=[("Normal", "Arial", 11.0, ("bold", "italic"))])
    style = DocxDocument(str(out)).styles["Normal"]
    assert style.font.name == "Arial"
    assert style.font.size.pt == 11.0
    assert style.font.bold is True
    assert style.font.italic is True


def test_edit_dry_run_does_not_write(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    before = source.read_bytes()
    result = edit(source, out=out, margins=(2.0, 2.0, 2.0, 2.0), dry_run=True)
    assert result.stats["operations"] == 1
    assert result.stats["plan"]
    assert not out.exists()
    assert source.read_bytes() == before


def test_edit_in_place_creates_backup(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    backup = source.with_name(source.name + ".bak")
    edit(source, in_place=True, replace=[("Текст для замены", "Новый текст")])
    assert backup.is_file()
    assert "Текст для замены" in "\n".join(p.text for p in DocxDocument(str(backup)).paragraphs)
    assert "Новый текст" in "\n".join(p.text for p in DocxDocument(str(source)).paragraphs)


def test_edit_in_place_without_backup(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    backup = source.with_name(source.name + ".bak")
    edit(source, in_place=True, replace=[("Текст для замены", "Новый текст")], backup=False)
    assert not backup.exists()


def test_edit_validation_failure_keeps_source(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    before = source.read_bytes()
    out = tmp_path / "out.docx"
    with pytest.raises(ValidationFailed, match="fmt.page.margins"):
        edit(
            source,
            out=out,
            margins=(3.0, 2.0, 1.0, 2.0),
            profile="report",
            validate=True,
        )
    assert not out.exists()
    assert source.read_bytes() == before


def test_edit_validation_passes_with_profile(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    result = edit(
        source,
        out=out,
        replace=[("Текст для замены", "Новый текст")],
        profile="report",
    )
    assert result.path == out
    assert out.is_file()


def test_edit_rejects_bad_inputs(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    with pytest.raises(DocmuxError, match="not found"):
        edit(tmp_path / "absent.docx", out=tmp_path / "out.docx", replace=[("a", "b")])

    markdown = tmp_path / "note.md"
    markdown.write_text("# Тема\n", encoding="utf-8")
    with pytest.raises(UnsupportedFormat):
        edit(markdown, out=tmp_path / "out.docx", replace=[("a", "b")])

    with pytest.raises(DocmuxError, match="no edit operations"):
        edit(source, out=tmp_path / "out.docx")

    with pytest.raises(DocmuxError, match="not both"):
        edit(
            source,
            out=tmp_path / "out.docx",
            in_place=True,
            replace=[("a", "b")],
        )

    with pytest.raises(DocmuxError, match="matches the source"):
        edit(source, out=source, replace=[("a", "b")])

    with pytest.raises(DocmuxError, match="image 9 not found"):
        edit(source, out=tmp_path / "out.docx", image_width=[(9, "3cm")])

    with pytest.raises(DocmuxError, match="table 9 not found"):
        edit(source, out=tmp_path / "out.docx", table_borders=[(9, 0.5)])

    with pytest.raises(DocmuxError, match="style not found"):
        edit(source, out=tmp_path / "out.docx", font=[("Missing", "Arial", 10.0, ())])

    with pytest.raises(DocmuxError, match="invalid size"):
        edit(source, out=tmp_path / "out.docx", image_width=[(1, "wide")])


def test_cli_edit_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    code = main(
        [
            "edit",
            str(source),
            "-o",
            str(out),
            "--margins",
            "2.0/2.0/2.0/2.0",
            "--repeat-header",
            "1=on",
            "--json",
        ]
    )
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "edit"
    assert payload["ok"] is True
    assert Path(payload["result"]["out"]) == out
    assert payload["result"]["dry_run"] is False
    assert len(payload["result"]["operations"]) == 2
    assert out.is_file()


def test_cli_edit_dry_run_human(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = make_docx(tmp_path)
    out = tmp_path / "out.docx"
    code = main(["edit", str(source), "-o", str(out), "--replace", "Текст=>Новый", "--dry-run"])
    assert code == ExitCode.OK
    output = capsys.readouterr().out
    assert "dry run" in output
    assert "would" in output
    assert not out.exists()


def test_cli_edit_in_place_cli(tmp_path: Path) -> None:
    source = make_docx(tmp_path)
    original = tmp_path / "original.docx"
    shutil.copyfile(source, original)
    code = main(
        ["edit", str(source), "--in-place", "--replace", "Текст для замены=>Правка", "--quiet"]
    )
    assert code == ExitCode.OK
    assert source.with_name(source.name + ".bak").is_file()
    assert "Правка" in "\n".join(p.text for p in DocxDocument(str(source)).paragraphs)
