from __future__ import annotations

from typing import ClassVar

from docmux.exit_codes import ExitCode


class DocmuxError(Exception):
    code: ClassVar[str] = "error"
    exit_code: ClassVar[ExitCode] = ExitCode.USAGE

    def __init__(self, message: str, hint: str | None = None) -> None:
        super().__init__(message)
        self.message = message
        self.hint = hint


class UnsupportedFormat(DocmuxError):
    code: ClassVar[str] = "unsupported_format"


class AssetMissing(DocmuxError):
    code: ClassVar[str] = "asset_missing"


class DialectError(DocmuxError):
    code: ClassVar[str] = "dialect_error"


class DependencyMissing(DocmuxError):
    code: ClassVar[str] = "dependency_missing"
    exit_code: ClassVar[ExitCode] = ExitCode.DEPENDENCY


class CorruptDocument(DocmuxError):
    code: ClassVar[str] = "corrupt_document"
    exit_code: ClassVar[ExitCode] = ExitCode.CORRUPT


class ValidationFailed(DocmuxError):
    code: ClassVar[str] = "validation_failed"
    exit_code: ClassVar[ExitCode] = ExitCode.VALIDATION
