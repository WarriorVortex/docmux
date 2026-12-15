from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path
from typing import Any

DEFAULT_PSM = "6"


def _ocr_config() -> str:
    psm = os.environ.get("DOCMUX_OCR_PSM", DEFAULT_PSM).strip()
    if not psm.isdigit() or not 0 <= int(psm) <= 13:
        psm = DEFAULT_PSM
    return f"--psm {psm}"


def _tesseract_candidates() -> list[Path]:
    candidates: list[Path] = []
    override = os.environ.get("DOCMUX_TESSERACT")
    if override:
        candidates.append(Path(override))
    found = shutil.which("tesseract")
    if found:
        candidates.append(Path(found))
    if sys.platform == "win32":
        for env_name in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_name)
            if base:
                candidates.append(Path(base) / "Tesseract-OCR" / "tesseract.exe")
                candidates.append(Path(base) / "Programs" / "Tesseract-OCR" / "tesseract.exe")
    else:
        candidates.extend(
            [
                Path("/usr/bin/tesseract"),
                Path("/usr/local/bin/tesseract"),
                Path("/opt/homebrew/bin/tesseract"),
            ]
        )
    return candidates


def find_tesseract() -> Path | None:
    for candidate in _tesseract_candidates():
        if candidate.is_file():
            return candidate
    return None


def _pytesseract() -> Any | None:
    try:
        import pytesseract
    except ImportError:
        return None
    binary = find_tesseract()
    if binary is not None:
        pytesseract.pytesseract.tesseract_cmd = str(binary)
    return pytesseract


def is_available() -> bool:
    if find_tesseract() is None:
        return False
    pytesseract = _pytesseract()
    if pytesseract is None:
        return False
    try:
        pytesseract.get_tesseract_version()
    except Exception:
        return False
    return True


def image_to_text(image: Any, lang: str) -> str:
    pytesseract = _pytesseract()
    if pytesseract is None:
        raise ImportError("pytesseract is not installed")
    return str(pytesseract.image_to_string(image, lang=lang, config=_ocr_config()))
