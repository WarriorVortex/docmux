from __future__ import annotations

import json
import subprocess
from typing import Any

from docmux.errors import CorruptDocument, DependencyMissing, DocmuxError


def parse_markdown(markdown_text: str, timeout: int = 60) -> dict[str, Any]:
    command = ["pandoc", "-f", "markdown", "-t", "json"]
    try:
        proc = subprocess.run(
            command,
            input=markdown_text,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
    except FileNotFoundError:
        raise DependencyMissing("pandoc not found", hint="install pandoc 3.1 or newer") from None
    except subprocess.TimeoutExpired:
        raise DocmuxError(f"pandoc timed out after {timeout} seconds") from None
    if proc.returncode != 0:
        detail = proc.stderr.strip().splitlines()
        tail = detail[-1] if detail else f"exit code {proc.returncode}"
        raise CorruptDocument(f"pandoc failed to parse markdown: {tail}")
    try:
        data = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise CorruptDocument(f"pandoc returned invalid JSON: {exc}") from None
    if not isinstance(data, dict) or "blocks" not in data:
        raise CorruptDocument("pandoc AST has no blocks")
    return data
