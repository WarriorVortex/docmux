from __future__ import annotations

import pytest

from docmux.errors import (
    AssetMissing,
    CorruptDocument,
    DependencyMissing,
    DialectError,
    DocmuxError,
    UnsupportedFormat,
    ValidationFailed,
)
from docmux.exit_codes import ExitCode


@pytest.mark.parametrize(
    ("error", "code", "exit_code"),
    [
        (DocmuxError("boom"), "error", ExitCode.USAGE),
        (UnsupportedFormat("boom"), "unsupported_format", ExitCode.USAGE),
        (AssetMissing("boom"), "asset_missing", ExitCode.USAGE),
        (DialectError("boom"), "dialect_error", ExitCode.USAGE),
        (DependencyMissing("boom"), "dependency_missing", ExitCode.DEPENDENCY),
        (CorruptDocument("boom"), "corrupt_document", ExitCode.CORRUPT),
        (ValidationFailed("boom"), "validation_failed", ExitCode.VALIDATION),
    ],
)
def test_error_exit_codes(error: DocmuxError, code: str, exit_code: ExitCode) -> None:
    assert error.code == code
    assert error.exit_code == exit_code


def test_error_keeps_message_and_hint() -> None:
    error = DependencyMissing("pandoc not found", hint="install pandoc 3.1 or newer")
    assert str(error) == "pandoc not found"
    assert error.message == "pandoc not found"
    assert error.hint == "install pandoc 3.1 or newer"
    assert isinstance(error, DocmuxError)
