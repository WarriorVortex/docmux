from __future__ import annotations

import json
from pathlib import Path

import pytest
from docx import Document as DocxDocument
from PIL import Image

from docmux import create, inspect_docx
from docmux.cli import main
from docmux.errors import DocmuxError, UnsupportedFormat
from docmux.exit_codes import ExitCode

SAMPLE_MD = """# Лабораторная работа

## Цель работы

Освоить **методы** и формулу $E = mc^2$.

Таблица 1 — Данные

| A | B |
|---|---|
| 1 | 2 |

![Схема](assets/pic.png){width=6cm}

``` {.python title="lab.py"}
print(1)
```
"""


def make_docx(tmp_path: Path) -> Path:
    assets = tmp_path / "assets"
    assets.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (120, 80), (30, 120, 200)).save(assets / "pic.png")
    source = tmp_path / "report.md"
    source.write_text(SAMPLE_MD, encoding="utf-8")
    return create(source, out=tmp_path / "report.docx").path


def test_structure_view(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="structure")
    assert data["view"] == "structure"
    assert data["tables"] == 1
    assert data["paragraphs"] >= 5
    kinds = [block["kind"] for block in data["blocks"]]
    assert "table" in kinds
    heading = next(
        block
        for block in data["blocks"]
        if block["kind"] == "paragraph" and block["text"] == "Лабораторная работа"
    )
    assert heading["style"] == "Heading 1"
    assert heading["outline_level"] == 1
    table_block = next(block for block in data["blocks"] if block["kind"] == "table")
    assert table_block["rows"] == 2
    assert table_block["columns"] == 2


def test_styles_view(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="styles")
    assert data["view"] == "styles"
    used = {item["style"]: item["paragraphs"] for item in data["used"]}
    assert "Heading 1" in used
    assert "DocmuxCode" in used
    assert "DocmuxCaptionTable" in used
    body_fonts = [
        item
        for item in data["fonts"]
        if item["font"] == "Times New Roman" and item["size_pt"] == 12.0
    ]
    assert body_fonts
    assert any(item["source"] in {"style", "run"} for item in body_fonts)
    assert any(item["font"] == "Courier New" and item["size_pt"] == 10.0 for item in data["fonts"])


def test_layout_view(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="layout")
    assert data["view"] == "layout"
    assert len(data["sections"]) == 1
    section = data["sections"][0]
    assert section["page_width_cm"] == 21.0
    assert section["page_height_cm"] == 29.7
    assert section["orientation"] == "portrait"
    assert section["margin_left_cm"] == 2.5
    assert section["margin_right_cm"] == 1.0
    assert section["margin_top_cm"] == 2.0
    assert section["margin_bottom_cm"] == 2.0
    assert section["header_text"] is None


def test_tables_view(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="tables")
    assert data["view"] == "tables"
    assert len(data["tables"]) == 1
    table = data["tables"][0]
    assert table["rows"] == 2
    assert table["columns"] == 2
    assert table["borders_pt"]["top"] == 0.5
    assert table["header_repeat"] is False
    assert table["autofit"] is True
    assert table["widths_cm"]
    first = next(cell for cell in table["cells"] if cell["row"] == 1 and cell["col"] == 1)
    assert first["text"] == "A"
    assert first["grid_span"] == 1
    assert first["v_merge"] is None
    assert first["shaded"] is False


def test_tables_view_detects_merges(tmp_path: Path) -> None:
    document = DocxDocument()
    table = document.add_table(rows=2, cols=3)
    table.cell(0, 0).text = "A"
    table.cell(0, 1).text = "B"
    table.cell(0, 2).text = "C"
    table.cell(1, 0).text = "1"
    table.cell(1, 1).text = "2"
    table.cell(1, 2).text = "3"
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(1, 2).merge(table.cell(0, 2))
    path = tmp_path / "merged.docx"
    document.save(str(path))
    data = inspect_docx(path, view="tables")
    cells = data["tables"][0]["cells"]
    assert any(cell["grid_span"] == 2 for cell in cells)
    assert any(cell["v_merge"] == "restart" for cell in cells)
    assert any(cell["v_merge"] == "continue" for cell in cells)


def test_media_view(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="media")
    assert data["view"] == "media"
    assert len(data["images"]) == 1
    image = data["images"][0]
    assert image["file"].startswith("word/media/")
    assert image["media_type"] == "image/png"
    assert image["width_cm"] == 6.0
    assert image["height_cm"] == pytest.approx(4.0, abs=0.05)
    assert image["anchor"] == "inline"


def test_math_view(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="math")
    assert data["view"] == "math"
    assert data["count"] >= 1
    equations = data["equations"]
    assert any("E" in item["text"] or "mc" in item["text"] for item in equations)
    assert all(item["paragraph"] is not None for item in equations)


def test_select_and_limits(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    assert inspect_docx(path, view="tables", select="tables.1.rows") == 2
    assert inspect_docx(path, view="tables", select="tables.1.cells.1.text") == "A"
    limited = inspect_docx(path, view="structure", max_items=2)
    assert len(limited["blocks"]) == 2
    with pytest.raises(DocmuxError, match="select path not found"):
        inspect_docx(path, view="tables", select="tables.1.missing")


def test_table_filter_and_errors(tmp_path: Path) -> None:
    path = make_docx(tmp_path)
    data = inspect_docx(path, view="tables", table=1)
    assert len(data["tables"]) == 1
    with pytest.raises(DocmuxError, match="table 2 not found"):
        inspect_docx(path, view="tables", table=2)
    with pytest.raises(DocmuxError, match="only with --view tables"):
        inspect_docx(path, view="structure", table=1)


def test_inspect_rejects_non_docx(tmp_path: Path) -> None:
    path = tmp_path / "note.md"
    path.write_text("# Заметка\n", encoding="utf-8")
    with pytest.raises(UnsupportedFormat):
        inspect_docx(path, view="structure")


def test_inspect_missing_target(tmp_path: Path) -> None:
    with pytest.raises(DocmuxError, match="not found"):
        inspect_docx(tmp_path / "absent.docx", view="structure")


def test_cli_inspect_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_docx(tmp_path)
    code = main(["inspect", str(path), "--view", "structure", "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "inspect"
    assert payload["ok"] is True
    assert payload["result"]["view"] == "structure"
    assert payload["result"]["data"]["view"] == "structure"


def test_cli_inspect_select(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_docx(tmp_path)
    code = main(["inspect", str(path), "--view", "tables", "--select", "tables.1.rows", "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["result"]["data"] == 2


def test_cli_inspect_human(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_docx(tmp_path)
    code = main(["inspect", str(path), "--view", "layout"])
    assert code == ExitCode.OK
    output = capsys.readouterr().out
    assert "layout:" in output
    assert "portrait" in output


def test_cli_inspect_quiet(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_docx(tmp_path)
    code = main(["inspect", str(path), "--view", "media", "--quiet"])
    assert code == ExitCode.OK
    captured = capsys.readouterr()
    assert captured.out == ""
    assert captured.err == ""


def test_cli_inspect_error_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["inspect", str(tmp_path / "absent.docx"), "--view", "media", "--json"])
    assert code == ExitCode.USAGE
    payload = json.loads(capsys.readouterr().out)
    assert payload["ok"] is False
    assert payload["error"]["code"] == "error"
