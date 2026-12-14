from __future__ import annotations

import shutil
from typing import Any


def is_available() -> bool:
    if shutil.which("tesseract") is None:
        return False
    try:
        import pytesseract
    except ImportError:
        return False
    try:
        pytesseract.get_tesseract_version()
    except Exception:
        return False
    return True


def image_to_text(image: Any, lang: str) -> str:
    import pytesseract

    return str(pytesseract.image_to_string(image, lang=lang))
