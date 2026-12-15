from __future__ import annotations

import os
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from docmux.deps import find_browser
from docmux.errors import DependencyMissing, DocmuxError


def build_pdf_css(profile: dict[str, Any]) -> str:
    page = profile["page"]
    fonts = profile["fonts"]
    sizes = profile["sizes"]
    table = profile["table"]
    caption = profile["caption"]
    margin_left = float(page["margin_left_cm"]) * 10.0
    margin_right = float(page["margin_right_cm"]) * 10.0
    margin_top = float(page["margin_top_cm"]) * 10.0
    margin_bottom = float(page["margin_bottom_cm"]) * 10.0
    body_font = str(fonts["body"])
    code_font = str(fonts["code"])
    body_pt = float(sizes["body_pt"])
    code_pt = float(sizes["code_pt"])
    border = float(table["border_pt"])
    caption_style = "italic" if caption["italic"] else "normal"
    return "\n".join(
        [
            f"@page {{ size: A4; margin: {margin_top:g}mm {margin_right:g}mm "
            f"{margin_bottom:g}mm {margin_left:g}mm; }}",
            f'html {{ font-family: "{body_font}", serif; font-size: {body_pt:g}pt; color: #000; }}',
            "body { margin: 0; max-width: none; line-height: 1.15; text-align: left; }",
            f"h1 {{ font-size: {float(sizes['h1_pt']):g}pt; }}",
            f"h2 {{ font-size: {float(sizes['h2_pt']):g}pt; }}",
            f"h3 {{ font-size: {float(sizes['h3_pt']):g}pt; }}",
            "h1, h2, h3 { font-family: inherit; page-break-after: avoid; }",
            "p { margin: 0 0 6pt; }",
            "figure { margin: 6pt 0; text-align: center; page-break-inside: avoid; }",
            f"figcaption {{ font-style: {caption_style}; text-align: center; "
            f"font-size: {body_pt:g}pt; }}",
            "img { max-width: 100%; }",
            f"table {{ border-collapse: collapse; margin: 0 auto 6pt; font-size: {body_pt:g}pt; }}",
            f"th, td {{ border: {border:g}pt solid #000; padding: 1pt 4pt; }}",
            "th { font-weight: bold; text-align: center; }",
            f'pre {{ font-family: "{code_font}", monospace; font-size: {code_pt:g}pt; '
            "white-space: pre-wrap; }",
            f'code {{ font-family: "{code_font}", monospace; font-size: {body_pt:g}pt; }}',
            f"pre code {{ font-size: {code_pt:g}pt; }}",
            "ul, ol { margin: 0 0 6pt; padding-left: 1.27cm; }",
        ]
    )


def export_pdf_direct(
    markdown_text: str,
    out_path: Path,
    base_dir: Path,
    profile: dict[str, Any],
    timeout: int = 180,
) -> None:
    browser = find_browser()
    if browser is None:
        raise DependencyMissing(
            "no browser found for pdf output",
            hint="install Microsoft Edge or Chromium",
        )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="docmux-pdf-") as temp_name:
        temp_dir = Path(temp_name)
        md_path = temp_dir / "input.md"
        md_path.write_text(markdown_text, encoding="utf-8")
        css_path = temp_dir / "style.css"
        css_path.write_text(build_pdf_css(profile), encoding="utf-8")
        html_path = temp_dir / "output.html"
        command = [
            "pandoc",
            str(md_path),
            "-t",
            "html5",
            "-s",
            "--mathml",
            "--embed-resources",
            "--css",
            str(css_path),
            "--resource-path",
            str(base_dir),
            "-o",
            str(html_path),
        ]
        try:
            proc = subprocess.run(
                command,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
        except FileNotFoundError:
            raise DependencyMissing(
                "pandoc not found", hint="install pandoc 3.1 or newer"
            ) from None
        except subprocess.TimeoutExpired:
            raise DocmuxError("pandoc timed out while preparing pdf") from None
        if proc.returncode != 0:
            lines = proc.stderr.strip().splitlines()
            tail = lines[-1] if lines else f"exit code {proc.returncode}"
            raise DocmuxError(f"pandoc failed to prepare pdf: {tail}")

        if out_path.exists():
            out_path.unlink()
        profile_dir = temp_dir / "browser-profile"
        browser_command = [
            str(browser),
            "--headless=new",
            "--disable-gpu",
            "--no-pdf-header-footer",
            "--virtual-time-budget=10000",
            f"--user-data-dir={profile_dir}",
            f"--print-to-pdf={out_path}",
            html_path.as_uri(),
        ]
        try:
            printed = subprocess.run(
                browser_command,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
        except subprocess.TimeoutExpired:
            raise DocmuxError("browser timed out while printing pdf") from None
        except OSError as exc:
            raise DocmuxError(f"browser failed to start: {exc}") from None
        if not out_path.is_file() or out_path.stat().st_size == 0:
            lines = printed.stderr.strip().splitlines()
            tail = lines[-1] if lines else f"exit code {printed.returncode}"
            raise DocmuxError(f"browser did not produce a pdf: {tail}")


WORD_SCRIPT = """
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($env:DOCMUX_DOCX, $false, $true)
    $doc.ExportAsFixedFormat($env:DOCMUX_PDF, 17)
} finally {
    if ($null -ne $doc) { $doc.Close(0) }
    if ($null -ne $word) { $word.Quit() }
    if ($null -ne $word) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
}
"""


def export_pdf_word(docx_path: Path, out_path: Path) -> None:
    if sys.platform != "win32":
        raise DependencyMissing(
            "Word export is supported on Windows only",
            hint="use --pdf-engine direct",
        )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if out_path.exists():
        out_path.unlink()
    env = dict(
        os.environ,
        DOCMUX_DOCX=str(docx_path.resolve()),
        DOCMUX_PDF=str(out_path.resolve()),
    )
    try:
        proc = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                WORD_SCRIPT,
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=180,
            env=env,
        )
    except FileNotFoundError:
        raise DependencyMissing(
            "PowerShell not found", hint="Word export is supported on Windows only"
        ) from None
    except subprocess.TimeoutExpired:
        raise DocmuxError("Word export timed out") from None
    if proc.returncode != 0 or not out_path.is_file() or out_path.stat().st_size == 0:
        lines = (proc.stderr or proc.stdout).strip().splitlines()
        tail = lines[-1] if lines else f"exit code {proc.returncode}"
        raise DocmuxError(
            f"Word export failed: {tail}",
            hint="check Microsoft Word installation",
        )
