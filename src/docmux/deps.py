from __future__ import annotations

import importlib.util
import os
import re
import shutil
import subprocess
import sys
from dataclasses import asdict, dataclass
from importlib.metadata import PackageNotFoundError
from importlib.metadata import version as package_version
from pathlib import Path
from typing import Any

from docmux.transforms.ocr import find_tesseract


@dataclass(frozen=True)
class DependencyCheck:
    name: str
    required: bool
    available: bool
    version: str | None = None
    detail: str | None = None
    hint: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _run_version(args: list[str]) -> tuple[bool, str | None, str | None]:
    try:
        proc = subprocess.run(
            args,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        return False, None, str(exc)
    if proc.returncode != 0:
        return False, None, (proc.stderr or proc.stdout).strip()[:200]
    output = (proc.stdout or proc.stderr).strip()
    first_line = output.splitlines()[0] if output else ""
    match = re.search(r"(\d+(?:\.\d+)+)", first_line)
    return True, match.group(1) if match else None, first_line or None


def _check_pandoc() -> DependencyCheck:
    ok, version, _ = _run_version(["pandoc", "--version"])
    if not ok or version is None:
        return DependencyCheck("pandoc", True, False, hint="install pandoc 3.1 or newer")
    parts = tuple(int(part) for part in version.split(".")[:2])
    if parts < (3, 1):
        return DependencyCheck(
            "pandoc", True, False, version, hint="pandoc 3.1 or newer is required"
        )
    return DependencyCheck("pandoc", True, True, version)


def _browser_candidates() -> list[Path]:
    candidates: list[Path] = []
    override = os.environ.get("DOCMUX_BROWSER")
    if override:
        candidates.append(Path(override))
    for name in (
        "google-chrome",
        "google-chrome-stable",
        "chromium",
        "chromium-browser",
        "chrome",
        "msedge",
    ):
        found = shutil.which(name)
        if found:
            candidates.append(Path(found))
    if sys.platform == "win32":
        for env_name in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_name)
            if base:
                candidates.append(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe")
        for env_name in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_name)
            if base:
                candidates.append(Path(base) / "Chromium" / "Application" / "chrome.exe")
        for env_name in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
            base = os.environ.get(env_name)
            if base:
                candidates.append(Path(base) / "Microsoft" / "Edge" / "Application" / "msedge.exe")
    elif sys.platform == "darwin":
        candidates.extend(
            [
                Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
                Path("/Applications/Chromium.app/Contents/MacOS/Chromium"),
                Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
            ]
        )
    return candidates


def find_browser() -> Path | None:
    for candidate in _browser_candidates():
        if candidate.is_file():
            return candidate
    return None


def _has_word() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg
    except ImportError:
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"):
            return True
    except OSError:
        return False


def _module_version(module: str, package: str) -> str | None:
    if importlib.util.find_spec(module) is None:
        return None
    try:
        return package_version(package)
    except PackageNotFoundError:
        return ""


def _check_tesseract() -> DependencyCheck:
    binary = find_tesseract()
    if binary is None:
        return DependencyCheck(
            "tesseract",
            False,
            False,
            hint=(
                "install tesseract with language data, set DOCMUX_TESSERACT, "
                'and pip install "docmux[ocr]"'
            ),
        )
    ok, version, _ = _run_version([str(binary), "--version"])
    has_wrapper = importlib.util.find_spec("pytesseract") is not None
    languages = ""
    try:
        proc = subprocess.run(
            [str(binary), "--list-langs"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
        )
        lines = [
            line.strip()
            for line in proc.stdout.splitlines()
            if line.strip() and " " not in line.strip() and line.strip() != "osd"
        ]
        languages = ", ".join(lines)
    except (OSError, subprocess.TimeoutExpired):
        languages = ""
    hint = None
    if not has_wrapper:
        hint = 'install the ocr extra: pip install "docmux[ocr]"'
    detail = f"languages: {languages}" if languages else None
    return DependencyCheck(
        "tesseract",
        False,
        ok and has_wrapper,
        version,
        detail=detail,
        hint=hint,
    )


def collect_deps() -> list[DependencyCheck]:
    browser = find_browser()
    docling_version = _module_version("docling", "docling")
    return [
        _check_pandoc(),
        DependencyCheck(
            "browser",
            False,
            browser is not None,
            detail=str(browser) if browser else None,
            hint="install Microsoft Edge or Chromium for pdf output",
        ),
        DependencyCheck(
            "word",
            False,
            _has_word(),
            hint="install Microsoft Word for pdf from docx",
        ),
        DependencyCheck(
            "docling",
            False,
            docling_version is not None,
            version=docling_version or None,
            hint='install the pdf-layout extra: pip install "docmux[pdf-layout]"',
        ),
        _check_tesseract(),
    ]
