from __future__ import annotations

import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

from docmux.transforms import ocr


def test_ocr_config_default(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("DOCMUX_OCR_PSM", raising=False)
    assert ocr._ocr_config() == "--psm 6"


def test_ocr_config_override(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("DOCMUX_OCR_PSM", "3")
    assert ocr._ocr_config() == "--psm 3"


def test_ocr_config_invalid_falls_back(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("DOCMUX_OCR_PSM", "99")
    assert ocr._ocr_config() == "--psm 6"
    monkeypatch.setenv("DOCMUX_OCR_PSM", "fast")
    assert ocr._ocr_config() == "--psm 6"


def test_image_to_text_uses_psm6(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    fake_binary = tmp_path / "tesseract.exe"
    fake_binary.write_bytes(b"x")
    calls: list[tuple[str, str, str]] = []

    def fake_image_to_string(image: object, lang: str, config: str = "") -> str:
        calls.append((str(image), lang, config))
        return "OK"

    fake_module = SimpleNamespace(
        pytesseract=SimpleNamespace(tesseract_cmd=""),
        image_to_string=fake_image_to_string,
    )
    monkeypatch.setitem(sys.modules, "pytesseract", fake_module)
    monkeypatch.setattr("docmux.transforms.ocr.find_tesseract", lambda: fake_binary)
    monkeypatch.delenv("DOCMUX_OCR_PSM", raising=False)
    assert ocr.image_to_text("img", "rus+eng") == "OK"
    assert calls == [("img", "rus+eng", "--psm 6")]
    assert fake_module.pytesseract.tesseract_cmd == str(fake_binary)
