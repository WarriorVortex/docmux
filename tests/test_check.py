from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest
from docx import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

from docmux import check, create, read
from docmux.cli import main
from docmux.errors import DocmuxError, UnsupportedFormat
from docmux.exit_codes import ExitCode

GOOD_MD = """# Лабораторная работа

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


def make_png(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (80, 60), (30, 120, 200)).save(path)
    return path


def make_good_docx(tmp_path: Path) -> Path:
    make_png(tmp_path / "assets" / "pic.png")
    source = tmp_path / "report.md"
    source.write_text(GOOD_MD, encoding="utf-8")
    result = create(source, out=tmp_path / "report.docx")
    return result.path


def rewrite_without_media(source: Path, target: Path) -> None:
    with (
        zipfile.ZipFile(source) as archive,
        zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output,
    ):
        for item in archive.infolist():
            if item.filename.startswith("word/media/"):
                continue
            output.writestr(item, archive.read(item.filename))


def test_check_good_docx(tmp_path: Path) -> None:
    path = make_good_docx(tmp_path)
    report = check(path, profile="report")
    assert report.errors == 0
    assert report.warnings == 0
    assert report.ok is True
    assert report.level == "integrity,format"
    payload = report.to_dict()
    assert payload["schema"] == "docmux/check/1"
    assert payload["summary"] == {"errors": 0, "warnings": 0, "info": 0}


def test_check_integrity_only_ignores_format(tmp_path: Path) -> None:
    path = make_good_docx(tmp_path)
    document = DocxDocument(str(path))
    document.sections[0].left_margin = Cm(3.0)
    document.save(str(path))
    integrity = check(path)
    assert integrity.findings == []
    assert integrity.level == "integrity"
    with_profile = check(path, profile="report")
    rules = {item.rule for item in with_profile.findings}
    assert "fmt.page.margins" in rules


def test_check_margins_error_cli(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_good_docx(tmp_path)
    document = DocxDocument(str(path))
    document.sections[0].left_margin = Cm(3.0)
    document.save(str(path))

    code = main(["check", str(path), "--profile", "report"])
    assert code == ExitCode.VALIDATION
    output = capsys.readouterr().out
    assert "fmt.page.margins" in output

    code = main(["check", str(path), "--profile", "report", "--json"])
    assert code == ExitCode.VALIDATION
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "check"
    assert payload["ok"] is False
    assert payload["result"]["schema"] == "docmux/check/1"
    findings = payload["result"]["findings"]
    assert any(item["rule"] == "fmt.page.margins" for item in findings)


def test_check_table_shading_warning(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_good_docx(tmp_path)
    document = DocxDocument(str(path))
    cell = document.tables[0].cell(0, 0)
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:fill"), "D9D9D9")
    tc_pr.append(shading)
    document.save(str(path))

    report = check(path, profile="report")
    rules = {item.rule: item for item in report.findings}
    assert "tbl.shading" in rules
    assert rules["tbl.shading"].severity == "warning"

    code = main(["check", str(path), "--profile", "report"])
    assert code == ExitCode.PARTIAL
    capsys.readouterr()

    code = main(["check", str(path), "--profile", "report", "--warnings-as-errors", "--quiet"])
    assert code == ExitCode.VALIDATION


def test_check_caption_numbering(tmp_path: Path) -> None:
    path = make_good_docx(tmp_path)
    document = DocxDocument(str(path))
    for paragraph in document.paragraphs:
        if paragraph.text.startswith("Таблица 1"):
            paragraph.runs[0].text = "Таблица 7 — Данные"
    document.save(str(path))
    report = check(path, profile="report")
    rules = {item.rule for item in report.findings}
    assert "fmt.caption.numbering" in rules


def test_check_broken_zip(tmp_path: Path) -> None:
    path = tmp_path / "broken.docx"
    path.write_bytes(b"not a zip at all")
    report = check(path)
    assert report.errors >= 1
    assert report.findings[0].rule == "zip.integrity"


def test_check_broken_relationship(tmp_path: Path) -> None:
    source = make_good_docx(tmp_path)
    broken = tmp_path / "broken.docx"
    rewrite_without_media(source, broken)
    report = check(broken)
    rules = {item.rule for item in report.findings}
    assert "rels.broken" in rules


def test_check_empty_document_warning(tmp_path: Path) -> None:
    path = tmp_path / "empty.docx"
    DocxDocument().save(str(path))
    report = check(path)
    rules = {item.rule: item for item in report.findings}
    assert "doc.empty" in rules
    assert rules["doc.empty"].severity == "warning"


def test_check_markdown_valid(tmp_path: Path) -> None:
    make_png(tmp_path / "assets" / "pic.png")
    path = tmp_path / "note.md"
    path.write_text("# Тема\n\nТекст с $x^2$.\n\n![Схема](assets/pic.png)\n", encoding="utf-8")
    report = check(path)
    assert report.findings == []
    assert report.level == "dialect"


def test_check_markdown_findings(tmp_path: Path) -> None:
    path = tmp_path / "bad.md"
    path.write_text(
        "# Тема\n\n"
        "Формула $x^2 без закрытия.\n\n"
        "![](/absolute/path.png)\n\n"
        "![](missing.png)\n\n"
        "| A | B |\n|---|---|\n| 1 |\n",
        encoding="utf-8",
    )
    report = check(path)
    rules = {item.rule: item for item in report.findings}
    assert rules["md.math.delimiter"].severity == "warning"
    assert rules["md.path.absolute"].severity == "error"
    assert rules["md.asset.missing"].severity == "error"
    assert rules["md.table.shape"].severity == "warning"


def test_check_markdown_code_ignored(tmp_path: Path) -> None:
    path = tmp_path / "note.md"
    path.write_text("# Тема\n\n```\n![](missing.png)\n$ odd\n```\n", encoding="utf-8")
    report = check(path)
    assert report.findings == []


def test_check_hub_valid_and_modified(tmp_path: Path) -> None:
    docx = DocxDocument()
    docx.add_heading("Отчёт", level=1)
    docx.add_paragraph("Текст.")
    source = tmp_path / "source.docx"
    docx.save(str(source))
    read(source, out=tmp_path / "hub", force=True)

    report = check(tmp_path / "hub")
    assert report.errors == 0
    assert report.level == "dialect,integrity"

    md = tmp_path / "hub" / "source.md"
    md.write_text("# Изменено\n", encoding="utf-8")
    report = check(tmp_path / "hub")
    rules = {item.rule for item in report.findings}
    assert "hub.hash" in rules


def test_check_hub_missing_manifest(tmp_path: Path) -> None:
    hub = tmp_path / "hub"
    hub.mkdir()
    (hub / "note.md").write_text("# Заметка\n\nТекст.\n", encoding="utf-8")
    report = check(hub)
    rules = {item.rule for item in report.findings}
    assert "hub.manifest" in rules


def test_check_unsupported_target(tmp_path: Path) -> None:
    path = tmp_path / "data.bin"
    path.write_bytes(b"binary")
    with pytest.raises(UnsupportedFormat):
        check(path)


def test_check_missing_target(tmp_path: Path) -> None:
    with pytest.raises(DocmuxError, match="not found"):
        check(tmp_path / "absent.docx")


def test_check_cli_quiet_and_only(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = make_good_docx(tmp_path)
    code = main(["check", str(path), "--profile", "report", "--only", "integrity", "--quiet"])
    assert code == ExitCode.OK
    captured = capsys.readouterr()
    assert captured.out == ""
    assert captured.err == ""
