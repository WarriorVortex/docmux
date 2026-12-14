from __future__ import annotations

from enum import IntEnum


class ExitCode(IntEnum):
    OK = 0
    NOT_IMPLEMENTED = 1
    USAGE = 2
    PARTIAL = 3
    DEPENDENCY = 4
    CORRUPT = 5
    VALIDATION = 6
