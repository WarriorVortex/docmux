from __future__ import annotations

import tomllib
from pathlib import Path
from typing import Any

from docmux.errors import DependencyMissing, DocmuxError

BUILTIN_PROFILE = Path(__file__).resolve().parent.parent / "profiles" / "report.toml"


def _merge(base: dict[str, Any], override: dict[str, Any], prefix: str = "") -> dict[str, Any]:
    result = dict(base)
    for key, value in override.items():
        full = f"{prefix}.{key}" if prefix else key
        if key not in base:
            raise DocmuxError(f"unknown profile key: {full}")
        if isinstance(value, dict):
            if not isinstance(base[key], dict):
                raise DocmuxError(f"profile key is not a table: {full}")
            result[key] = _merge(base[key], value, full)
        elif isinstance(base[key], dict):
            raise DocmuxError(f"profile key must be a table: {full}")
        else:
            result[key] = value
    return result


def load_profile(spec: str = "report") -> dict[str, Any]:
    base: dict[str, Any] = tomllib.loads(BUILTIN_PROFILE.read_text(encoding="utf-8"))
    if spec == "report":
        return base
    path = Path(spec).expanduser()
    if not path.is_file():
        raise DependencyMissing(
            f"profile not found: {spec}",
            hint="use --profile report or a path to a TOML profile",
        )
    try:
        data: dict[str, Any] = tomllib.loads(path.read_text(encoding="utf-8"))
    except tomllib.TOMLDecodeError as exc:
        raise DocmuxError(f"invalid profile TOML: {exc}") from None
    if data.get("schema") not in {None, "docmux/profile/1"}:
        raise DocmuxError(f"unsupported profile schema: {data.get('schema')}")
    data.pop("schema", None)
    data.pop("name", None)
    return _merge(base, data)


def _toml_value(value: Any) -> str:
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, str):
        return f'"{value}"'
    return str(value)


def format_profile(profile: dict[str, Any]) -> str:
    lines: list[str] = []
    scalars = {key: value for key, value in profile.items() if not isinstance(value, dict)}
    for key, value in scalars.items():
        lines.append(f"{key} = {_toml_value(value)}")
    for section, values in profile.items():
        if not isinstance(values, dict):
            continue
        if lines:
            lines.append("")
        lines.append(f"[{section}]")
        for key, value in values.items():
            lines.append(f"{key} = {_toml_value(value)}")
    return "\n".join(lines)
