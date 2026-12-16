from __future__ import annotations

import argparse
import json
import re
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from docmux import __version__, api
from docmux.contracts import (
    CLI_SCHEMA,
    CONTRACT_CLI,
    CONTRACT_MANIFEST,
    CONTRACT_MD,
    CONTRACT_PROFILE,
    CONTRACTS,
)
from docmux.errors import DocmuxError
from docmux.exit_codes import ExitCode
from docmux.model import BuildResult, Document, Loss

CHECK_LEVELS = ("integrity", "dialect", "format")
TARGET_FORMATS = ("docx", "html", "odt", "rtf", "epub", "pptx", "pdf")
FONT_FLAGS = ("bold", "italic")
DIMENSION_PATTERN = re.compile(r"^\d+(?:\.\d+)?(?:cm|px)$")
RANGE_PATTERN = re.compile(r"^\d+(?:-\d*)?(?:,\d+(?:-\d*)?)*$")


def _positive_int(value: str) -> int:
    try:
        number = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError(f"expected integer, got {value!r}") from None
    if number <= 0:
        raise argparse.ArgumentTypeError("expected a positive integer")
    return number


def _page_range(value: str) -> str:
    if not RANGE_PATTERN.match(value):
        raise argparse.ArgumentTypeError(f"invalid range {value!r}; expected e.g. 1-3,7,10-")
    return value


def _csv_tokens(value: str) -> tuple[str, ...]:
    tokens = tuple(part.strip() for part in value.split(",") if part.strip())
    if not tokens:
        raise argparse.ArgumentTypeError("expected a non-empty comma-separated list")
    return tokens


def _check_levels(value: str) -> tuple[str, ...]:
    tokens = _csv_tokens(value)
    unknown = [token for token in tokens if token not in CHECK_LEVELS]
    if unknown:
        raise argparse.ArgumentTypeError(f"unknown check level: {', '.join(unknown)}")
    return tokens


def _margins(value: str) -> tuple[float, float, float, float]:
    parts = value.split("/")
    if len(parts) != 4:
        raise argparse.ArgumentTypeError("expected left/top/right/bottom")
    try:
        numbers = tuple(float(part) for part in parts)
    except ValueError:
        raise argparse.ArgumentTypeError("margins must be numbers") from None
    if any(number <= 0 or number > 10 for number in numbers):
        raise argparse.ArgumentTypeError("margins must be within (0, 10] cm")
    return (numbers[0], numbers[1], numbers[2], numbers[3])


def _image_width(value: str) -> tuple[int, str]:
    match = re.fullmatch(r"(\d+)=(.+)", value.strip())
    if match is None:
        raise argparse.ArgumentTypeError("expected N=WIDTH, e.g. 3=12cm")
    index = int(match.group(1))
    width = match.group(2).strip()
    if index <= 0:
        raise argparse.ArgumentTypeError("image index must be positive")
    if not DIMENSION_PATTERN.match(width):
        raise argparse.ArgumentTypeError("width must be like 12cm or 300px")
    return index, width


def _table_borders(value: str) -> tuple[int | str, float]:
    match = re.fullmatch(r"(\d+|all)=(\d+(?:\.\d+)?)pt", value.strip())
    if match is None:
        raise argparse.ArgumentTypeError("expected N=P or all=P, e.g. 2=0.5pt")
    width = float(match.group(2))
    if width <= 0 or width > 3:
        raise argparse.ArgumentTypeError("border width must be within (0, 3] pt")
    if match.group(1) == "all":
        return ("all", width)
    index = int(match.group(1))
    if index <= 0:
        raise argparse.ArgumentTypeError("table index must be positive")
    return (index, width)


def _repeat_header(value: str) -> tuple[int, bool]:
    match = re.fullmatch(r"(\d+)=(on|off)", value.strip())
    if match is None:
        raise argparse.ArgumentTypeError("expected N=on or N=off")
    index = int(match.group(1))
    if index <= 0:
        raise argparse.ArgumentTypeError("table index must be positive")
    return (index, match.group(2) == "on")


def _replace(value: str) -> tuple[str, str]:
    if "=>" not in value:
        raise argparse.ArgumentTypeError("expected OLD=>NEW")
    old, new = value.split("=>", 1)
    if not old:
        raise argparse.ArgumentTypeError("OLD must not be empty")
    return (old, new)


def _font(value: str) -> tuple[str, str, float, tuple[str, ...]]:
    match = re.fullmatch(
        r"(?P<style>[^=]+)=(?P<family>[^,]+),(?P<size>\d+(?:\.\d+)?)(?:,(?P<flags>[a-z,]+))?",
        value.strip(),
    )
    if match is None:
        raise argparse.ArgumentTypeError("expected STYLE=FAMILY,SIZE[,bold][,italic]")
    flags = tuple(part for part in (match.group("flags") or "").split(",") if part)
    unknown = [flag for flag in flags if flag not in FONT_FLAGS]
    if unknown:
        raise argparse.ArgumentTypeError(f"unknown font flag: {', '.join(unknown)}")
    return (
        match.group("style").strip(),
        match.group("family").strip(),
        float(match.group("size")),
        flags,
    )


def _key_value(value: str) -> tuple[str, str]:
    if "=" not in value:
        raise argparse.ArgumentTypeError("expected KEY=VALUE")
    key, item = value.split("=", 1)
    if not key.strip():
        raise argparse.ArgumentTypeError("KEY must not be empty")
    return (key.strip(), item)


class _ExtendLevels(argparse.Action):
    def __call__(
        self,
        parser: argparse.ArgumentParser,
        namespace: argparse.Namespace,
        values: Any,
        option_string: str | None = None,
    ) -> None:
        current: list[str] = list(getattr(namespace, self.dest, None) or [])
        current.extend(values)
        setattr(namespace, self.dest, current)


def _warning_lines(doc: Document) -> list[str]:
    lines: list[str] = []
    for loss in doc.manifest.losses:
        if loss.severity in {"warning", "error"}:
            where = f" [{loss.where}]" if loss.where else ""
            message = f": {loss.message}" if loss.message else ""
            lines.append(f"{loss.code}{where}{message}")
    lines.extend(doc.manifest.warnings)
    return lines


def _print_read_human(doc: Document, verbose: bool) -> None:
    if doc.out is None:
        return
    source_name = doc.path.name if doc.path is not None else ""
    md_path = doc.out / str(doc.manifest.output.get("md", ""))
    if doc.skipped:
        print(f"read: {source_name} -> {md_path} (up to date)")
    else:
        print(f"read: {source_name} -> {md_path}")
        meta = doc.manifest.adapter
        print(f"  adapter: {meta.get('name')} {meta.get('version')} ({meta.get('quality')})")
        stats = doc.manifest.stats
        print(
            "  stats: headings {headings}, paragraphs {paragraphs}, tables {tables}, "
            "images {images}, equations {equations}".format(
                headings=stats.get("headings", 0),
                paragraphs=stats.get("paragraphs", 0),
                tables=stats.get("tables", 0),
                images=stats.get("images", 0),
                equations=stats.get("equations", 0),
            )
        )
    for loss in doc.manifest.losses:
        where = f" at {loss.where}" if loss.where else ""
        count = f" x{loss.count}" if loss.count != 1 else ""
        message = f": {loss.message}" if loss.message else ""
        print(f"  {loss.severity} {loss.code}{count}{where}{message}")
    for warning in doc.manifest.warnings:
        print(f"  warning: {warning}")
    if verbose:
        print(f"  timing: {doc.manifest.timing_ms} ms")


def _cmd_read(args: argparse.Namespace) -> int:
    if args.no_images and args.images is not None and args.images != "none":
        raise DocmuxError("cannot combine --no-images with --images " + args.images)
    images = args.images if args.images is not None else ("none" if args.no_images else "hybrid")
    doc = api.read(
        args.source,
        out=args.out,
        assets=args.assets,
        adapter=args.adapter,
        quality=args.quality,
        pages=args.pages,
        slides=args.slides,
        sheets=args.sheets,
        images=images,
        track_changes=args.track_changes,
        encoding=args.encoding,
        vault=args.vault,
        timeout=args.timeout,
        max_pages=args.max_pages,
        max_rows=args.max_rows,
        ocr=args.ocr,
        ocr_lang=args.ocr_lang,
        force=args.force,
    )
    has_warning = any(loss.severity == "warning" for loss in doc.manifest.losses)
    code = ExitCode.PARTIAL if has_warning else ExitCode.OK
    if args.json and doc.out is not None:
        md_name = str(doc.manifest.output.get("md", ""))
        result = {
            "out": str(doc.out),
            "md": str(doc.out / md_name),
            "assets": [
                str(doc.out / str(item)) for item in doc.manifest.output.get("assets") or []
            ],
            "manifest": str(doc.out / "manifest.json"),
            "up_to_date": doc.skipped,
        }
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "read",
            "ok": True,
            "result": result,
            "warnings": _warning_lines(doc),
            "error": None,
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        _print_read_human(doc, args.verbose)
    return int(code)


def _loss_line(loss: Loss) -> str:
    count = f" x{loss.count}" if loss.count != 1 else ""
    where = f" at {loss.where}" if loss.where else ""
    message = f": {loss.message}" if loss.message else ""
    return f"{loss.code}{count}{where}{message}"


def _cmd_create(args: argparse.Namespace) -> int:
    metadata = dict(args.metadata) if args.metadata else None
    result: BuildResult = api.create(
        args.source,
        out=args.out,
        to=args.to,
        profile=args.profile,
        dialect=args.dialect,
        typography=args.typography,
        asset_path=args.asset_path,
        metadata=metadata,
        pdf_engine=args.pdf_engine,
        keep_docx=args.keep_docx,
        validate=not args.no_validate,
        force=args.force,
    )
    has_warning = any(loss.severity == "warning" for loss in result.losses)
    code = ExitCode.PARTIAL if has_warning else ExitCode.OK
    if args.json:
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "create",
            "ok": True,
            "result": {
                "out": str(result.path),
                "format": result.format,
                "stats": result.stats,
            },
            "warnings": [
                _loss_line(loss) for loss in result.losses if loss.severity in {"warning", "error"}
            ],
            "error": None,
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        print(f"create: {args.source} -> {result.path}")
        stats = result.stats
        print(
            "  stats: headings {headings}, paragraphs {paragraphs}, tables {tables}, "
            "images {images}, equations {equations}".format(
                headings=stats.get("headings", 0),
                paragraphs=stats.get("paragraphs", 0),
                tables=stats.get("tables", 0),
                images=stats.get("images", 0),
                equations=stats.get("equations", 0),
            )
        )
        for loss in result.losses:
            print(f"  {loss.severity} {_loss_line(loss)}")
    return int(code)


def _cmd_deps(args: argparse.Namespace) -> int:
    checks = api.deps()
    ok = all(check.available for check in checks if check.required)
    code = ExitCode.OK if ok else ExitCode.DEPENDENCY
    if args.json:
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "deps",
            "ok": ok,
            "result": {"checks": [check.to_dict() for check in checks]},
            "warnings": [],
            "error": None
            if ok
            else {
                "code": "dependency_missing",
                "message": "required dependencies are missing",
                "hint": "see checks for details",
            },
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        for check in checks:
            status = "ok" if check.available else "missing"
            requirement = "required" if check.required else "optional"
            version = f" {check.version}" if check.version else ""
            detail = f" ({check.detail})" if check.detail else ""
            print(f"{status:8} {check.name} {requirement}{version}{detail}")
            if not check.available and check.hint:
                print(f"         hint: {check.hint}")
    return int(code)


def _cmd_profiles_show(args: argparse.Namespace) -> int:
    from docmux.build.profile import format_profile, load_profile

    profile_data = load_profile(args.name)
    if args.json:
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "profiles",
            "ok": True,
            "result": {"name": args.name, "profile": profile_data},
            "warnings": [],
            "error": None,
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        print(format_profile(profile_data))
    return int(ExitCode.OK)


def _cmd_check(args: argparse.Namespace) -> int:
    report = api.check(
        args.target,
        only=args.only,
        profile=args.profile,
        max_findings=args.max_findings,
        warnings_as_errors=args.warnings_as_errors,
    )
    errors, warnings = report.errors, report.warnings
    failed = errors > 0 or (warnings > 0 and args.warnings_as_errors)
    code = ExitCode.VALIDATION if failed else ExitCode.PARTIAL if warnings > 0 else ExitCode.OK
    ok = not failed
    if args.json:
        payload = report.to_dict(max_findings=args.max_findings)
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "check",
            "ok": ok,
            "result": payload,
            "warnings": [],
            "error": None
            if ok
            else {
                "code": "validation_failed",
                "message": f"{errors} error(s), {warnings} warning(s)",
                "hint": "see findings",
            },
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        print(f"check: {args.target} ({report.level})")
        print(f"  errors: {errors}, warnings: {warnings}, info: {report.infos}")
        shown = report.findings[: args.max_findings]
        for finding in shown:
            where = f" [{finding.where}]" if finding.where else ""
            print(f"  {finding.severity:7} {finding.rule}{where}: {finding.message}")
            if finding.hint:
                print(f"          hint: {finding.hint}")
        hidden = len(report.findings) - len(shown)
        if hidden > 0:
            print(f"  ... and {hidden} more")
    return int(code)


def _format_inspect(data: Any, view: str) -> str:
    if not isinstance(data, dict) or data.get("view") != view:
        return json.dumps(data, ensure_ascii=False, indent=2)
    if view == "structure":
        lines = [f"structure: {data['paragraphs']} paragraphs, {data['tables']} tables"]
        for block in data["blocks"]:
            if block["kind"] == "paragraph":
                style = block.get("style") or "-"
                lines.append(f"  {block['index']:>3} [{style}] {block['text']}")
            else:
                lines.append(f"  table {block['index']}: {block['rows']}x{block['columns']}")
        return "\n".join(lines)
    if view == "styles":
        lines = ["styles:"]
        for item in data["fonts"]:
            lines.append(
                f"  {item['font']} {item['size_pt']} pt bold={item['bold']} "
                f"italic={item['italic']} ({item['source']}, runs={item['runs']})"
            )
        used = ", ".join(f"{item['style']}({item['paragraphs']})" for item in data["used"])
        lines.append(f"  used styles: {used}")
        return "\n".join(lines)
    if view == "layout":
        lines = ["layout:"]
        for section in data["sections"]:
            lines.append(
                f"  section {section['index']}: "
                f"{section['page_width_cm']}x{section['page_height_cm']} cm "
                f"{section['orientation']}, margins "
                f"{section['margin_left_cm']}/{section['margin_top_cm']}/"
                f"{section['margin_right_cm']}/{section['margin_bottom_cm']} cm"
            )
        return "\n".join(lines)
    if view == "tables":
        lines = []
        for table in data["tables"]:
            borders = table["borders_pt"]
            border_text = (
                ", ".join(f"{key}={value}" for key, value in borders.items() if value is not None)
                if borders
                else "none"
            )
            lines.append(
                f"table {table['index']}: {table['rows']}x{table['columns']}, "
                f"borders: {border_text or 'none'}, "
                f"header_repeat={table['header_repeat']}"
            )
            for cell in table["cells"]:
                extras: list[str] = []
                if cell["grid_span"] > 1:
                    extras.append(f"span={cell['grid_span']}")
                if cell["v_merge"]:
                    extras.append(f"v_merge={cell['v_merge']}")
                suffix = f" [{', '.join(extras)}]" if extras else ""
                lines.append(f"  ({cell['row']},{cell['col']}) {cell['text']}{suffix}")
        return "\n".join(lines) or "tables: none"
    if view == "media":
        lines = [f"media: {len(data['images'])} image(s)"]
        for item in data["images"]:
            alt = f" alt={item['alt']!r}" if item["alt"] else ""
            lines.append(
                f"  {item['index']}. {item['file']} "
                f"{item['width_cm']}x{item['height_cm']} cm {item['anchor']}{alt}"
            )
        return "\n".join(lines)
    if view == "math":
        lines = [f"math: {data['count']} formula(s)"]
        for item in data["equations"]:
            lines.append(
                f"  {item['index']}. paragraph {item['paragraph']} "
                f"display={item['display']}: {item['text']}"
            )
        return "\n".join(lines)
    return json.dumps(data, ensure_ascii=False, indent=2)


def _cmd_inspect(args: argparse.Namespace) -> int:
    data = api.inspect_docx(
        args.source,
        view=args.view,
        select=args.select,
        table=args.table,
        max_items=args.max_items,
    )
    if args.json:
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "inspect",
            "ok": True,
            "result": {"view": args.view, "data": data},
            "warnings": [],
            "error": None,
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        print(_format_inspect(data, args.view))
    return int(ExitCode.OK)


def _cmd_edit(args: argparse.Namespace) -> int:
    result = api.edit(
        args.source,
        out=args.out,
        in_place=args.in_place,
        margins=args.margins,
        image_width=args.image_width,
        table_borders=args.table_borders,
        repeat_header=args.repeat_header,
        replace=args.replace,
        font=args.font,
        dry_run=args.dry_run,
        backup=not args.no_backup,
        validate=not args.no_validate,
        profile=args.profile,
    )
    plan = [str(item) for item in result.stats.get("plan", [])]
    if args.json:
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "edit",
            "ok": True,
            "result": {
                "out": str(result.path),
                "dry_run": args.dry_run,
                "operations": plan,
            },
            "warnings": [],
            "error": None,
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        suffix = " (dry run)" if args.dry_run else ""
        print(f"edit: {args.source} -> {result.path}{suffix}")
        prefix = "would " if args.dry_run else ""
        for line in plan:
            print(f"  {prefix}{line}")
    return int(ExitCode.OK)


def _cmd_version(args: argparse.Namespace) -> int:
    result = {
        "version": __version__,
        "contracts": {
            "md": CONTRACT_MD,
            "manifest": CONTRACT_MANIFEST,
            "cli": CONTRACT_CLI,
            "profile": CONTRACT_PROFILE,
        },
    }
    if args.json:
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": "version",
            "ok": True,
            "result": result,
            "warnings": [],
            "error": None,
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not args.quiet:
        print(f"docmux {__version__}")
        print("contracts: " + ", ".join(CONTRACTS))
    return int(ExitCode.OK)


def _emit_error(args: argparse.Namespace, error: DocmuxError) -> None:
    if getattr(args, "json", False):
        envelope: dict[str, Any] = {
            "schema": CLI_SCHEMA,
            "command": getattr(args, "command", None),
            "ok": False,
            "result": None,
            "warnings": [],
            "error": {
                "code": error.code,
                "message": error.message,
                "hint": error.hint,
            },
        }
        print(json.dumps(envelope, ensure_ascii=False))
    elif not getattr(args, "quiet", False):
        print(f"docmux: error: {error.message}", file=sys.stderr)
        if error.hint:
            print(f"hint: {error.hint}", file=sys.stderr)


def _common_parent() -> argparse.ArgumentParser:
    parent = argparse.ArgumentParser(add_help=False)
    output = parent.add_mutually_exclusive_group()
    output.add_argument(
        "--json",
        action="store_true",
        help="emit a machine-readable JSON envelope on stdout",
    )
    output.add_argument("--quiet", action="store_true", help="suppress non-error output")
    parent.add_argument(
        "--verbose",
        action="store_true",
        help="show adapter, timings and tool versions",
    )
    return parent


def _add_read(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser(
        "read",
        parents=[common],
        help="convert a document to md, assets and manifest",
    )
    parser.set_defaults(handler=_cmd_read)
    parser.add_argument("source", type=Path, help="input document")
    parser.add_argument("-o", "--out", type=Path, metavar="DIR", help="output hub directory")
    parser.add_argument("--assets", default="assets", metavar="NAME", help="assets directory name")
    parser.add_argument("--adapter", default="auto", metavar="NAME", help="force an adapter")
    parser.add_argument("--quality", choices=("standard", "high"), default="standard")
    parser.add_argument("--pages", type=_page_range, metavar="RANGE")
    parser.add_argument("--slides", type=_page_range, metavar="RANGE")
    parser.add_argument("--sheets", type=_csv_tokens, metavar="LIST")
    parser.add_argument(
        "--images",
        choices=("all", "hybrid", "none"),
        default=None,
        help="image extraction mode: all, hybrid (default) or none",
    )
    parser.add_argument("--no-images", action="store_true", help="skip image extraction")
    parser.add_argument(
        "--track-changes",
        dest="track_changes",
        choices=("accept", "all", "reject"),
        default="accept",
    )
    parser.add_argument("--encoding", choices=("auto", "utf-8", "cp1251"), default="auto")
    parser.add_argument("--ocr", choices=("auto", "on", "off"), default="auto")
    parser.add_argument("--ocr-lang", dest="ocr_lang", default="rus+eng", metavar="LANGS")
    parser.add_argument("--vault", type=Path, metavar="DIR")
    parser.add_argument("--timeout", type=_positive_int, default=300, metavar="SEC")
    parser.add_argument(
        "--max-pages", dest="max_pages", type=_positive_int, default=500, metavar="N"
    )
    parser.add_argument(
        "--max-rows", dest="max_rows", type=_positive_int, default=5000, metavar="N"
    )
    parser.add_argument("--force", action="store_true", help="re-read and overwrite the hub")


def _add_check(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser(
        "check",
        parents=[common],
        help="validate a document, markdown file or hub",
    )
    parser.set_defaults(handler=_cmd_check)
    parser.add_argument("target", type=Path, help="docx, md or hub directory")
    parser.add_argument(
        "--only",
        dest="only",
        action=_ExtendLevels,
        type=_check_levels,
        default=None,
        metavar="LEVELS",
        help="comma-separated levels: integrity, dialect, format",
    )
    parser.add_argument("--profile", metavar="NAME|PATH")
    parser.add_argument("--max-findings", dest="max_findings", type=_positive_int, default=100)
    parser.add_argument("--warnings-as-errors", dest="warnings_as_errors", action="store_true")


def _add_edit(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser(
        "edit",
        parents=[common],
        help="edit a docx without rebuilding it",
    )
    parser.set_defaults(handler=_cmd_edit)
    parser.add_argument("source", type=Path, help="input docx")
    parser.add_argument("-o", "--out", type=Path, metavar="OUT", help="output docx")
    parser.add_argument("--in-place", dest="in_place", action="store_true")
    parser.add_argument("--margins", type=_margins, metavar="L/T/R/B")
    parser.add_argument(
        "--image-width",
        dest="image_width",
        action="append",
        type=_image_width,
        default=[],
        metavar="N=W",
    )
    parser.add_argument(
        "--table-borders",
        dest="table_borders",
        action="append",
        type=_table_borders,
        default=[],
        metavar="N=P|all=P",
    )
    parser.add_argument(
        "--repeat-header",
        dest="repeat_header",
        action="append",
        type=_repeat_header,
        default=[],
        metavar="N=on|off",
    )
    parser.add_argument(
        "--replace",
        action="append",
        type=_replace,
        default=[],
        metavar="OLD=>NEW",
    )
    parser.add_argument(
        "--font",
        action="append",
        type=_font,
        default=[],
        metavar="STYLE=SPEC",
    )
    parser.add_argument("--dry-run", dest="dry_run", action="store_true")
    parser.add_argument("--no-backup", dest="no_backup", action="store_true")
    parser.add_argument("--no-validate", dest="no_validate", action="store_true")
    parser.add_argument("--profile", metavar="NAME|PATH")


def _add_create(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser(
        "create",
        parents=[common],
        help="build a document from markdown",
    )
    parser.set_defaults(handler=_cmd_create)
    parser.add_argument("source", type=Path, help="input markdown file")
    parser.add_argument("-o", "--out", type=Path, metavar="OUT", help="output file")
    parser.add_argument("--to", dest="to", choices=TARGET_FORMATS)
    parser.add_argument("--profile", default="report", metavar="NAME|PATH")
    parser.add_argument(
        "--dialect",
        choices=("auto", "gfm", "obsidian", "authoring"),
        default="auto",
    )
    parser.add_argument("--typography", action="store_true")
    parser.add_argument(
        "--asset-path",
        dest="asset_path",
        action="append",
        type=Path,
        default=[],
        metavar="DIR",
    )
    parser.add_argument(
        "--metadata",
        action="append",
        type=_key_value,
        default=[],
        metavar="K=V",
    )
    parser.add_argument(
        "--pdf-engine",
        dest="pdf_engine",
        choices=("direct", "docx"),
        default="direct",
    )
    parser.add_argument("--keep-docx", dest="keep_docx", action="store_true")
    parser.add_argument("--no-validate", dest="no_validate", action="store_true")
    parser.add_argument("--force", action="store_true", help="overwrite the output file")


def _add_inspect(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser("inspect", parents=[common], help="inspect docx semantics")
    parser.set_defaults(handler=_cmd_inspect)
    parser.add_argument("source", type=Path, help="input docx")
    parser.add_argument(
        "--view",
        required=True,
        choices=("structure", "styles", "layout", "tables", "media", "math"),
    )
    parser.add_argument("--select", metavar="PATH")
    parser.add_argument("--table", type=_positive_int, metavar="N")
    parser.add_argument("--max-items", dest="max_items", type=_positive_int, default=50)


def _add_deps(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser("deps", parents=[common], help="check the runtime environment")
    parser.set_defaults(handler=_cmd_deps)


def _add_version(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser("version", parents=[common], help="show package and contract versions")
    parser.set_defaults(handler=_cmd_version)


def _add_profiles(sub: Any, common: argparse.ArgumentParser) -> None:
    parser = sub.add_parser("profiles", help="inspect format profiles")
    profiles = parser.add_subparsers(dest="profiles_command", required=True)
    show = profiles.add_parser("show", parents=[common], help="show the effective profile")
    show.set_defaults(handler=_cmd_profiles_show)
    show.add_argument("name", metavar="NAME")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docmux",
        description="Convert documents to readable Markdown and build documents from Markdown.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__} ({', '.join(CONTRACTS)})",
    )
    sub = parser.add_subparsers(dest="command", required=True)
    common = _common_parent()
    _add_read(sub, common)
    _add_check(sub, common)
    _add_edit(sub, common)
    _add_create(sub, common)
    _add_inspect(sub, common)
    _add_deps(sub, common)
    _add_version(sub, common)
    _add_profiles(sub, common)
    return parser


def _validate(parser: argparse.ArgumentParser, args: argparse.Namespace) -> None:
    command = args.command
    if command == "edit":
        has_operation = (
            args.margins is not None
            or bool(args.image_width)
            or bool(args.table_borders)
            or bool(args.repeat_header)
            or bool(args.replace)
            or bool(args.font)
        )
        if not has_operation:
            parser.error("edit: at least one operation is required")
        if bool(args.out) == bool(args.in_place):
            parser.error("edit: specify exactly one of --out or --in-place")
    elif command == "create":
        suffix = args.out.suffix.lower().lstrip(".") if args.out is not None else ""
        if args.to is None:
            if suffix and suffix not in TARGET_FORMATS:
                parser.error(f"create: unsupported output extension '.{suffix}'")
            args.to = suffix or "docx"
        elif suffix and suffix != args.to:
            parser.error(f"create: --to {args.to} does not match output extension '.{suffix}'")


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = build_parser()
    args = parser.parse_args(argv)
    _validate(parser, args)
    return args


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        return int(args.handler(args))
    except DocmuxError as error:
        _emit_error(args, error)
        return int(error.exit_code)
