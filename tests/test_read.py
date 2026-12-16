from __future__ import annotations

import io
import json
import shutil
from pathlib import Path

import pytest
from docx import Document as DocxDocument
from docx.shared import Inches as DocxInches
from openpyxl import Workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from docmux import read
from docmux.cli import main
from docmux.dispatch import detect_format
from docmux.errors import CorruptDocument, DependencyMissing, DocmuxError, UnsupportedFormat
from docmux.exit_codes import ExitCode
from docmux.losses import SEVERITY


def make_png(path: Path) -> Path:
    Image.new("RGB", (48, 32), (180, 40, 40)).save(path)
    return path


def make_docx(path: Path, *, heading: bool = True) -> Path:
    document = DocxDocument()
    if heading:
        document.add_heading("Отчёт", level=1)
    document.add_paragraph("Текст абзаца.")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Ключ"
    table.cell(0, 1).text = "Значение"
    table.cell(1, 0).text = "a"
    table.cell(1, 1).text = "1"
    image_path = make_png(path.with_suffix(".png"))
    document.add_picture(str(image_path), width=DocxInches(1))
    document.save(str(path))
    return path


def make_pptx(path: Path) -> Path:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = "Первый слайд"
    body = slide.placeholders[1]
    body.text = "Пункт один"
    body.text_frame.add_paragraph().text = "Пункт два"
    slide.notes_slide.notes_text_frame.text = "Заметка докладчика"

    slide2 = presentation.slides.add_slide(presentation.slide_layouts[5])
    slide2.shapes.title.text = "Таблица"
    table = slide2.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(4), Inches(1)).table
    table.cell(0, 0).text = "Колонка A"
    table.cell(0, 1).text = "Колонка B"
    table.cell(1, 0).text = "1"
    table.cell(1, 1).text = "2"

    image_path = make_png(path.with_suffix(".png"))
    slide3 = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide3.shapes.add_picture(str(image_path), Inches(1), Inches(1), Inches(1), Inches(1))
    presentation.save(str(path))
    return path


def make_xlsx(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Данные"
    sheet["A1"] = "Имя"
    sheet["B1"] = "Значение"
    sheet["A2"] = "x"
    sheet["B2"] = 1
    sheet["A3"] = "y"
    sheet["B3"] = "=B2*2"
    sheet.merge_cells("A4:B4")
    sheet["A4"] = "Объединено"
    workbook.save(str(path))
    return path


def _write_pdf(path: Path, objects: list[bytes]) -> Path:
    data = b"%PDF-1.4\n"
    offsets: list[int] = []
    for index, body in enumerate(objects, start=1):
        offsets.append(len(data))
        data += f"{index} 0 obj\n".encode() + body + b"\nendobj\n"
    xref = len(data)
    data += f"xref\n0 {len(objects) + 1}\n".encode()
    data += b"0000000000 65535 f \n"
    for offset in offsets:
        data += f"{offset:010d} 00000 n \n".encode()
    data += (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n"
    ).encode()
    path.write_bytes(data)
    return path


def make_pdf(path: Path, text: str | None = "Hello PDF world") -> Path:
    content = b""
    if text is not None:
        content = b"BT /F1 12 Tf 72 720 Td (" + text.encode("latin-1") + b") Tj ET"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 5 0 R >> >> >>",
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    return _write_pdf(path, objects)


def make_pdf_with_image(path: Path) -> Path:
    buffer = io.BytesIO()
    Image.new("RGB", (60, 40), (200, 30, 30)).save(buffer, format="JPEG")
    image_bytes = buffer.getvalue()
    content = b"q 100 0 0 50 72 600 cm /Im1 Do Q\nBT /F1 12 Tf 72 720 Td (Picture below) Tj ET"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 6 0 R >> /XObject << /Im1 5 0 R >> >> >>",
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
        b"<< /Type /XObject /Subtype /Image /Width 60 /Height 40 /ColorSpace /DeviceRGB "
        b"/BitsPerComponent 8 /Filter /DCTDecode /Length "
        + str(len(image_bytes)).encode()
        + b" >>\nstream\n"
        + image_bytes
        + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    return _write_pdf(path, objects)


def make_pdf_two_texts_with_image(path: Path) -> Path:
    buffer = io.BytesIO()
    Image.new("RGB", (60, 40), (200, 30, 30)).save(buffer, format="JPEG")
    image_bytes = buffer.getvalue()
    content = (
        b"BT /F1 12 Tf 72 720 Td (Before image) Tj ET\n"
        b"q 100 0 0 50 72 600 cm /Im1 Do Q\n"
        b"BT /F1 12 Tf 72 540 Td (After image) Tj ET"
    )
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 6 0 R >> /XObject << /Im1 5 0 R >> >> >>",
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
        b"<< /Type /XObject /Subtype /Image /Width 60 /Height 40 /ColorSpace /DeviceRGB "
        b"/BitsPerComponent 8 /Filter /DCTDecode /Length "
        + str(len(image_bytes)).encode()
        + b" >>\nstream\n"
        + image_bytes
        + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    return _write_pdf(path, objects)


def test_read_docx(tmp_path: Path) -> None:
    source = make_docx(tmp_path / "report.docx")
    doc = read(source)
    out_dir = tmp_path / "report"
    assert doc.out == out_dir
    assert doc.skipped is False
    md = (out_dir / "report.md").read_text(encoding="utf-8")
    assert "# Отчёт" in md
    assert "Текст абзаца." in md
    assert "Ключ" in md and "Значение" in md
    assert "![" in md and "assets/img-01" in md
    asset = out_dir / "assets" / "img-01.png"
    assert asset.is_file()
    manifest = json.loads((out_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["schema"] == "docmux/manifest/1"
    assert manifest["source"]["format"] == "docx"
    assert manifest["adapter"]["name"] == "pandoc"
    assert manifest["stats"]["headings"] >= 1
    assert manifest["stats"]["tables"] >= 1
    assert manifest["stats"]["images"] >= 1
    assert manifest["output"]["assets"] == ["assets/img-01.png"]
    assert manifest["coverage"]["pages"] is None


def test_read_docx_formula(tmp_path: Path) -> None:
    import math2docx

    document = DocxDocument()
    document.add_heading("Формулы", level=1)
    paragraph = document.add_paragraph("Выражение: ")
    math2docx.add_math(paragraph, "E = mc^2")
    source = tmp_path / "math.docx"
    document.save(str(source))
    doc = read(source)
    assert "$" in doc.md
    assert "`" not in doc.md.split("$")[1]
    assert doc.manifest.stats["equations"] >= 1


def test_read_docx_without_headings_reports_loss(tmp_path: Path) -> None:
    source = make_docx(tmp_path / "plain.docx", heading=False)
    doc = read(source)
    codes = [loss.code for loss in doc.manifest.losses]
    assert "headings.none" in codes
    loss = next(item for item in doc.manifest.losses if item.code == "headings.none")
    assert loss.severity == SEVERITY["headings.none"] == "warning"


def test_read_docx_reports_headers_and_comments(tmp_path: Path) -> None:
    source = tmp_path / "rich.docx"
    document = DocxDocument()
    document.add_heading("Заголовок", level=1)
    section = document.sections[0]
    section.header.paragraphs[0].text = "Колонтитул"
    document.add_paragraph("Текст")
    document.save(str(source))
    doc = read(source)
    codes = [loss.code for loss in doc.manifest.losses]
    assert "headers.footers" in codes


def test_read_is_idempotent(tmp_path: Path) -> None:
    source = make_docx(tmp_path / "report.docx")
    first = read(source)
    second = read(source)
    assert first.skipped is False
    assert second.skipped is True
    assert second.manifest == first.manifest

    md_path = tmp_path / "report" / "report.md"
    md_path.write_text("# Изменено вручную\n", encoding="utf-8")
    with pytest.raises(DocmuxError, match="modified"):
        read(source)

    forced = read(source, force=True)
    assert forced.skipped is False
    assert "# Отчёт" in forced.md


def test_read_requires_force_for_foreign_directory(tmp_path: Path) -> None:
    source = make_docx(tmp_path / "report.docx")
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    (out_dir / "notes.txt").write_text("keep me", encoding="utf-8")
    with pytest.raises(DocmuxError, match="not empty"):
        read(source, out=out_dir)
    doc = read(source, out=out_dir, force=True)
    assert doc.skipped is False
    assert (out_dir / "notes.txt").read_text(encoding="utf-8") == "keep me"
    assert (out_dir / "manifest.json").is_file()


def test_read_no_images(tmp_path: Path) -> None:
    source = make_docx(tmp_path / "report.docx")
    doc = read(source, images=False)
    assert doc.assets == []
    assert "![" not in doc.md
    codes = [loss.code for loss in doc.manifest.losses]
    assert "images.disabled" in codes
    assert not (tmp_path / "report" / "assets").exists() or not any(
        (tmp_path / "report" / "assets").iterdir()
    )


def test_read_pptx(tmp_path: Path) -> None:
    source = make_pptx(tmp_path / "slides.pptx")
    doc = read(source)
    out_dir = tmp_path / "slides"
    md = (out_dir / "slides.md").read_text(encoding="utf-8")
    assert "## Первый слайд" in md
    assert "Пункт один" in md and "Пункт два" in md
    assert "Заметка докладчика" in md
    assert "## Таблица" in md and "Колонка A" in md
    assert "assets/img-01.png" in md
    assert (out_dir / "assets" / "img-01.png").is_file()
    assert doc.manifest.coverage["slides"] == 3
    assert doc.manifest.stats["headings"] == 3


def test_read_pptx_slide_range(tmp_path: Path) -> None:
    source = make_pptx(tmp_path / "slides.pptx")
    doc = read(source, slides="1")
    assert "Первый слайд" in doc.md
    assert "Таблица" not in doc.md
    assert doc.manifest.coverage["slides_read"] == 1


def test_read_xlsx(tmp_path: Path) -> None:
    source = make_xlsx(tmp_path / "protocol.xlsx")
    doc = read(source)
    md = doc.md
    assert "## Данные" in md
    assert "| Имя | Значение |" in md
    assert "| x | 1 |" in md
    assert "Объединено" in md
    codes = {loss.code: loss for loss in doc.manifest.losses}
    assert codes["tables.merged"].count >= 1
    assert codes["xlsx.formulas"].count == 1
    assert codes["xlsx.formulas"].severity == "info"
    assert doc.manifest.coverage["sheets"] == 1


def test_read_pdf(tmp_path: Path) -> None:
    source = make_pdf(tmp_path / "lecture.pdf")
    doc = read(source)
    assert "Hello PDF world" in doc.md
    assert doc.manifest.adapter["name"] == "pdfplumber"
    assert doc.manifest.coverage["pages"] == 1
    assert doc.manifest.coverage["pages_with_text"] == 1
    assert any(loss.code == "headings.none" for loss in doc.manifest.losses)


def test_read_pdf_extracts_images(tmp_path: Path) -> None:
    source = make_pdf_with_image(tmp_path / "lecture.pdf")
    doc = read(source)
    out_dir = tmp_path / "lecture"
    assert "![](assets/img-01.jpg)" in doc.md
    asset = out_dir / "assets" / "img-01.jpg"
    assert asset.is_file()
    assert asset.read_bytes().startswith(b"\xff\xd8")
    assert doc.manifest.output["assets"] == ["assets/img-01.jpg"]
    codes = {loss.code for loss in doc.manifest.losses}
    assert "images.skipped" not in codes


def test_clean_table_rejects_noise() -> None:
    from docmux.adapters.pdf import _clean_table

    assert _clean_table([["Г п", ""], ["", "еометрические преобразования"]]) is None
    assert _clean_table([["", ""], ["", ""]]) is None
    assert _clean_table([["A", "B"], ["1", "2"]]) == [["A", "B"], ["1", "2"]]
    assert _clean_table([["A", "", ""], ["1", "", "2"]]) == [["A", ""], ["1", "2"]]


def test_read_pdf_places_images_between_text(tmp_path: Path) -> None:
    source = make_pdf_two_texts_with_image(tmp_path / "order.pdf")
    doc = read(source)
    md = doc.md
    assert md.index("Before image") < md.index("![](assets/img-01.jpg)") < md.index("After image")
    assert (tmp_path / "order" / "assets" / "img-01.jpg").is_file()


def test_read_pdf_no_images(tmp_path: Path) -> None:
    source = make_pdf_with_image(tmp_path / "lecture.pdf")
    doc = read(source, images=False)
    assert doc.assets == []
    assert "![" not in doc.md
    skipped = next(loss for loss in doc.manifest.losses if loss.code == "images.disabled")
    assert skipped.count == 1


def test_read_scanned_pdf_fails(tmp_path: Path) -> None:
    source = make_pdf(tmp_path / "scan.pdf", text=None)
    with pytest.raises(CorruptDocument, match="no text layer"):
        read(source)


def test_read_scanned_pdf_uses_ocr(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    source = make_pdf(tmp_path / "scan.pdf", text=None)
    monkeypatch.setattr("docmux.transforms.ocr.is_available", lambda: True)
    monkeypatch.setattr("docmux.transforms.ocr.image_to_text", lambda image, lang: "OCR text")
    doc = read(source)
    assert "OCR text" in doc.md
    assert doc.manifest.coverage["pages_ocr"] == 1
    loss = next(item for item in doc.manifest.losses if item.code == "pdf.ocr")
    assert loss.severity == "info"
    assert loss.count == 1


def test_read_scanned_pdf_requires_ocr_engine(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = make_pdf(tmp_path / "scan.pdf", text=None)
    monkeypatch.setattr("docmux.transforms.ocr.is_available", lambda: False)
    with pytest.raises(DependencyMissing, match="OCR is not available"):
        read(source, ocr="on")


def test_read_scanned_pdf_ocr_off(tmp_path: Path) -> None:
    source = make_pdf(tmp_path / "scan.pdf", text=None)
    with pytest.raises(CorruptDocument, match="no text layer"):
        read(source, ocr="off")


def test_read_markdown_normalizes(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_bytes(b"\xef\xbb\xbf# Title\r\n\r\n\r\n\r\nText\r\n")
    doc = read(source)
    assert doc.md == "# Title\n\nText\n"
    assert doc.manifest.source["format"] == "md"
    assert doc.out == tmp_path / "note"


def test_detect_format_by_signature(tmp_path: Path) -> None:
    source = make_docx(tmp_path / "report.docx")
    disguised = tmp_path / "report.bin"
    shutil.copyfile(source, disguised)
    assert detect_format(disguised) == "docx"
    doc = read(disguised)
    assert "# Отчёт" in doc.md


def test_detect_legacy_format(tmp_path: Path) -> None:
    source = tmp_path / "old.doc"
    source.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
    with pytest.raises(UnsupportedFormat, match="legacy"):
        detect_format(source)


def test_read_unsupported_format(tmp_path: Path) -> None:
    source = tmp_path / "archive.zip"
    source.write_bytes(b"not a document")
    with pytest.raises(UnsupportedFormat):
        read(source)


def test_read_missing_file(tmp_path: Path) -> None:
    with pytest.raises(DocmuxError, match="not found"):
        read(tmp_path / "missing.pdf")


def test_cli_read_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = make_docx(tmp_path / "report.docx")
    code = main(["read", str(source), "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "read"
    assert payload["ok"] is True
    assert payload["error"] is None
    assert Path(payload["result"]["md"]).is_file()
    assert Path(payload["result"]["manifest"]).is_file()
    assert payload["result"]["up_to_date"] is False

    code = main(["read", str(source), "--json"])
    payload = json.loads(capsys.readouterr().out)
    assert code == ExitCode.OK
    assert payload["result"]["up_to_date"] is True


def test_cli_read_warning_exit_code(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = make_docx(tmp_path / "plain.docx", heading=False)
    code = main(["read", str(source)])
    assert code == ExitCode.PARTIAL
    captured = capsys.readouterr()
    assert "headings.none" in captured.out


def test_cli_read_error_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["read", str(tmp_path / "missing.pdf"), "--json"])
    assert code == ExitCode.USAGE
    payload = json.loads(capsys.readouterr().out)
    assert payload["ok"] is False
    assert payload["error"]["code"] == "error"


def test_cli_read_quiet(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = make_docx(tmp_path / "report.docx")
    code = main(["read", str(source), "--quiet"])
    assert code == ExitCode.OK
    captured = capsys.readouterr()
    assert captured.out == ""
    assert captured.err == ""


def _locators_doc(path: Path) -> tuple[dict[str, object], str]:
    data = json.loads(path.read_text(encoding="utf-8"))
    return data, path.read_text(encoding="utf-8")


def _slice_lines(md: str, unit: dict[str, object]) -> str:
    start = int(unit["line_start"])
    end = int(unit["line_end"])
    return "\n".join(md.splitlines()[start - 1 : end])


def test_read_pdf_writes_locators_and_keeps_idempotency(tmp_path: Path) -> None:
    source = make_pdf(tmp_path / "lecture.pdf")
    doc = read(source)
    out_dir = tmp_path / "lecture"
    locators_path = out_dir / "locators.json"
    assert locators_path.is_file()
    assert doc.locators
    locator = doc.locators[0]
    assert (locator.kind, locator.index) == ("page", 1)
    data, _ = _locators_doc(locators_path)
    assert data["schema"] == "docmux/locators/1"
    units = data["units"]
    assert isinstance(units, list)
    assert units[0]["kind"] == "page"
    assert units[0]["index"] == 1
    assert "Hello PDF world" in _slice_lines(doc.md, units[0])
    manifest = json.loads((out_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["output"]["locators"] == "locators.json"
    again = read(source)
    assert again.skipped is True
    assert again.locators == doc.locators
    locators_path.write_text('{"schema":"docmux/locators/1","units":[]}\n', encoding="utf-8")
    with pytest.raises(DocmuxError, match="md or assets were modified"):
        read(source)


def test_read_pdf_multipage_locators_map_each_page(tmp_path: Path) -> None:
    content1 = b"BT /F1 12 Tf 72 720 Td (First page) Tj ET"
    content2 = b"BT /F1 12 Tf 72 720 Td (Second page) Tj ET"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 7 0 R >> >> >>",
        b"<< /Length " + str(len(content1)).encode() + b" >>\nstream\n" + content1 + b"\nendstream",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R "
        b"/Resources << /Font << /F1 7 0 R >> >> >>",
        b"<< /Length " + str(len(content2)).encode() + b" >>\nstream\n" + content2 + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    source = _write_pdf(tmp_path / "two.pdf", objects)
    doc = read(source)
    assert [(loc.kind, loc.index) for loc in doc.locators] == [("page", 1), ("page", 2)]
    first, second = doc.locators
    assert first.line_end < second.line_start
    data, _ = _locators_doc(tmp_path / "two" / "locators.json")
    units = data["units"]
    assert isinstance(units, list)
    assert "First page" in _slice_lines(doc.md, units[0])
    assert "Second page" in _slice_lines(doc.md, units[1])
    assert "First page" not in _slice_lines(doc.md, units[1])


def test_read_pptx_writes_slide_locators(tmp_path: Path) -> None:
    source = make_pptx(tmp_path / "slides.pptx")
    doc = read(source)
    assert [(loc.kind, loc.index) for loc in doc.locators] == [
        ("slide", 1),
        ("slide", 2),
        ("slide", 3),
    ]
    data, _ = _locators_doc(tmp_path / "slides" / "locators.json")
    units = data["units"]
    assert isinstance(units, list)
    assert all(unit["kind"] == "slide" for unit in units)
    for unit in units:
        assert int(unit["line_start"]) <= int(unit["line_end"])
        assert _slice_lines(doc.md, unit).startswith("## ")
    selected = read(source, slides="2", out=tmp_path / "slides-selected")
    assert [(loc.kind, loc.index) for loc in selected.locators] == [("slide", 2)]


def test_read_xlsx_writes_sheet_locators(tmp_path: Path) -> None:
    source = make_xlsx(tmp_path / "book.xlsx")
    doc = read(source)
    assert len(doc.locators) == 1
    locator = doc.locators[0]
    assert locator.kind == "sheet"
    assert locator.index == 1
    assert locator.name
    assert "## " in _slice_lines(doc.md, locator.to_dict())
    data, _ = _locators_doc(tmp_path / "book" / "locators.json")
    units = data["units"]
    assert isinstance(units, list)
    assert units[0]["name"] == locator.name


def test_read_markdown_has_no_locators_file(tmp_path: Path) -> None:
    source = tmp_path / "note.md"
    source.write_text("# Title\n\nText\n", encoding="utf-8")
    doc = read(source)
    assert doc.locators == ()
    assert not (tmp_path / "note" / "locators.json").exists()


def _make_pdf_with_image_only_page(path: Path) -> Path:
    buffer = io.BytesIO()
    Image.new("RGB", (60, 40), (20, 120, 220)).save(buffer, format="JPEG")
    image_bytes = buffer.getvalue()
    text_content = b"BT /F1 12 Tf 72 720 Td (Text page) Tj ET"
    image_content = b"q 612 0 0 792 0 0 cm /Im1 Do Q"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 7 0 R >> >> >>",
        b"<< /Length "
        + str(len(text_content)).encode()
        + b" >>\nstream\n"
        + text_content
        + b"\nendstream",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R "
        b"/Resources << /XObject << /Im1 8 0 R >> >> >>",
        b"<< /Length "
        + str(len(image_content)).encode()
        + b" >>\nstream\n"
        + image_content
        + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Type /XObject /Subtype /Image /Width 60 /Height 40 /ColorSpace /DeviceRGB "
        b"/BitsPerComponent 8 /Filter /DCTDecode /Length "
        + str(len(image_bytes)).encode()
        + b" >>\nstream\n"
        + image_bytes
        + b"\nendstream",
    ]
    return _write_pdf(path, objects)


def _make_pdf_repeated_background(path: Path) -> Path:
    buffer = io.BytesIO()
    Image.new("RGB", (60, 40), (240, 240, 240)).save(buffer, format="JPEG")
    image_bytes = buffer.getvalue()
    content1 = b"BT /F1 12 Tf 72 720 Td (First page) Tj ET\nq 612 0 0 792 0 0 cm /Im1 Do Q"
    content2 = b"BT /F1 12 Tf 72 720 Td (Second page) Tj ET\nq 612 0 0 792 0 0 cm /Im1 Do Q"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 7 0 R >> /XObject << /Im1 8 0 R >> >> >>",
        b"<< /Length " + str(len(content1)).encode() + b" >>\nstream\n" + content1 + b"\nendstream",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R "
        b"/Resources << /Font << /F1 7 0 R >> /XObject << /Im1 8 0 R >> >> >>",
        b"<< /Length " + str(len(content2)).encode() + b" >>\nstream\n" + content2 + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Type /XObject /Subtype /Image /Width 60 /Height 40 /ColorSpace /DeviceRGB "
        b"/BitsPerComponent 8 /Filter /DCTDecode /Length "
        + str(len(image_bytes)).encode()
        + b" >>\nstream\n"
        + image_bytes
        + b"\nendstream",
    ]
    return _write_pdf(path, objects)


def test_read_pdf_images_modes_extract_image_only_page(tmp_path: Path) -> None:
    source = _make_pdf_with_image_only_page(tmp_path / "scan-slide.pdf")
    hybrid = read(source)
    assert len(hybrid.assets) == 1
    assert "![](assets/img-01.jpg)" in hybrid.md
    assert hybrid.manifest.adapter["options"]["images"] == "hybrid"
    codes = {loss.code for loss in hybrid.manifest.losses}
    assert "images.skipped" not in codes
    assert "images.background" not in codes
    assert "images.disabled" not in codes
    all_images = read(source, images="all", out=tmp_path / "all")
    assert all_images.manifest.adapter["options"]["images"] == "all"
    assert len(all_images.assets) == 1
    none = read(source, images="none", out=tmp_path / "none")
    assert none.assets == []
    assert "![" not in none.md
    assert none.manifest.adapter["options"]["images"] == "none"
    loss = next(loss for loss in none.manifest.losses if loss.code == "images.disabled")
    assert loss.count == 1


def test_read_pdf_hybrid_skips_repeated_background(tmp_path: Path) -> None:
    source = _make_pdf_repeated_background(tmp_path / "background.pdf")
    hybrid = read(source)
    assert hybrid.assets == []
    assert "![" not in hybrid.md
    loss = next(loss for loss in hybrid.manifest.losses if loss.code == "images.background")
    assert loss.count == 2
    all_images = read(source, images="all", out=tmp_path / "all")
    assert len(all_images.assets) == 1
    assert "![](assets/img-01.jpg)" in all_images.md
    codes = {loss.code for loss in all_images.manifest.losses}
    assert "images.background" not in codes


def test_read_pptx_images_modes(tmp_path: Path) -> None:
    source = make_pptx(tmp_path / "slides.pptx")
    all_images = read(source)
    assert len(all_images.assets) == 1
    none = read(source, images="none", out=tmp_path / "none")
    assert none.assets == []
    assert "![" not in none.md
    loss = next(loss for loss in none.manifest.losses if loss.code == "images.disabled")
    assert loss.count == 1
