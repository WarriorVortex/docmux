from __future__ import annotations

import json
from pathlib import Path

import pytest

from docmux import __version__
from docmux.cli import main, parse_args
from docmux.exit_codes import ExitCode


def test_version_exits_zero(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["--version"])
    assert exc.value.code == 0
    output = capsys.readouterr().out
    assert __version__ in output
    assert "manifest/1" in output
    assert "cli/1" in output


def test_missing_command_is_usage_error() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args([])
    assert exc.value.code == ExitCode.USAGE


def test_read_defaults() -> None:
    args = parse_args(["read", "lecture.pdf"])
    assert args.command == "read"
    assert args.source == Path("lecture.pdf")
    assert args.out is None
    assert args.assets == "assets"
    assert args.adapter == "auto"
    assert args.quality == "standard"
    assert args.pages is None
    assert args.slides is None
    assert args.sheets is None
    assert args.no_images is False
    assert args.track_changes == "accept"
    assert args.encoding == "auto"
    assert args.vault is None
    assert args.timeout == 300
    assert args.max_pages == 500
    assert args.max_rows == 5000
    assert args.ocr == "auto"
    assert args.ocr_lang == "rus+eng"
    assert args.force is False
    assert args.json is False
    assert args.quiet is False
    assert args.verbose is False


def test_read_all_options() -> None:
    args = parse_args(
        [
            "read",
            "x.pdf",
            "-o",
            "out",
            "--assets",
            "img",
            "--adapter",
            "pdfplumber",
            "--quality",
            "high",
            "--pages",
            "1-3,7",
            "--slides",
            "1-5",
            "--sheets",
            "Лист1, Лист2",
            "--no-images",
            "--track-changes",
            "all",
            "--encoding",
            "cp1251",
            "--ocr",
            "on",
            "--ocr-lang",
            "eng",
            "--vault",
            "vault",
            "--timeout",
            "60",
            "--max-pages",
            "100",
            "--max-rows",
            "200",
            "--force",
            "--json",
        ]
    )
    assert args.out == Path("out")
    assert args.assets == "img"
    assert args.adapter == "pdfplumber"
    assert args.quality == "high"
    assert args.pages == "1-3,7"
    assert args.slides == "1-5"
    assert args.sheets == ("Лист1", "Лист2")
    assert args.no_images is True
    assert args.track_changes == "all"
    assert args.encoding == "cp1251"
    assert args.ocr == "on"
    assert args.ocr_lang == "eng"
    assert args.vault == Path("vault")
    assert args.timeout == 60
    assert args.max_pages == 100
    assert args.max_rows == 200
    assert args.force is True
    assert args.json is True


@pytest.mark.parametrize(
    "argv",
    [
        ["read", "x.pdf", "--quality", "ultra"],
        ["read", "x.pdf", "--pages", "abc"],
        ["read", "x.pdf", "--timeout", "0"],
        ["read", "x.pdf", "--track-changes", "keep"],
        ["read", "x.pdf", "--encoding", "koi8-r"],
        ["read", "x.pdf", "--json", "--quiet"],
    ],
)
def test_read_rejects_invalid_values(argv: list[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(argv)
    assert exc.value.code == ExitCode.USAGE


def test_check_defaults() -> None:
    args = parse_args(["check", "report.docx"])
    assert args.command == "check"
    assert args.target == Path("report.docx")
    assert args.only is None
    assert args.profile is None
    assert args.max_findings == 100
    assert args.warnings_as_errors is False


def test_check_levels_accumulate() -> None:
    args = parse_args(["check", "x.docx", "--only", "integrity,format", "--only", "dialect"])
    assert args.only == ["integrity", "format", "dialect"]


def test_check_rejects_unknown_level() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["check", "x.docx", "--only", "integrity,deep"])
    assert exc.value.code == ExitCode.USAGE


def test_edit_requires_operation() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["edit", "in.docx", "-o", "out.docx"])
    assert exc.value.code == ExitCode.USAGE


def test_edit_requires_exactly_one_output() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["edit", "in.docx", "--replace", "a=>b"])
    assert exc.value.code == ExitCode.USAGE

    with pytest.raises(SystemExit) as exc:
        parse_args(["edit", "in.docx", "-o", "out.docx", "--in-place", "--replace", "a=>b"])
    assert exc.value.code == ExitCode.USAGE


def test_edit_parses_operations() -> None:
    args = parse_args(
        [
            "edit",
            "in.docx",
            "--in-place",
            "--margins",
            "2.5/2.0/1.0/2.0",
            "--image-width",
            "3=12cm",
            "--table-borders",
            "all=0.5pt",
            "--table-borders",
            "2=1.0pt",
            "--repeat-header",
            "1=off",
            "--replace",
            "старое=>новое",
            "--font",
            "Heading 1=Times New Roman,16,bold",
            "--dry-run",
            "--no-backup",
            "--no-validate",
            "--profile",
            "report",
        ]
    )
    assert args.source == Path("in.docx")
    assert args.in_place is True
    assert args.out is None
    assert args.margins == (2.5, 2.0, 1.0, 2.0)
    assert args.image_width == [(3, "12cm")]
    assert args.table_borders == [("all", 0.5), (2, 1.0)]
    assert args.repeat_header == [(1, False)]
    assert args.replace == [("старое", "новое")]
    assert args.font == [("Heading 1", "Times New Roman", 16.0, ("bold",))]
    assert args.dry_run is True
    assert args.no_backup is True
    assert args.no_validate is True
    assert args.profile == "report"


def test_edit_accepts_out() -> None:
    args = parse_args(["edit", "in.docx", "-o", "out.docx", "--replace", "a=>b"])
    assert args.out == Path("out.docx")
    assert args.in_place is False


@pytest.mark.parametrize(
    "argv",
    [
        ["edit", "in.docx", "-o", "out.docx", "--margins", "2.5/2.0/1.0"],
        ["edit", "in.docx", "-o", "out.docx", "--margins", "0/2/1/2"],
        ["edit", "in.docx", "-o", "out.docx", "--image-width", "0=12cm"],
        ["edit", "in.docx", "-o", "out.docx", "--image-width", "3=wide"],
        ["edit", "in.docx", "-o", "out.docx", "--table-borders", "all=9pt"],
        ["edit", "in.docx", "-o", "out.docx", "--repeat-header", "1=maybe"],
        ["edit", "in.docx", "-o", "out.docx", "--replace", "no-arrow"],
        ["edit", "in.docx", "-o", "out.docx", "--font", "Heading 1=Times New Roman,16,underline"],
    ],
)
def test_edit_rejects_invalid_operations(argv: list[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(argv)
    assert exc.value.code == ExitCode.USAGE


def test_create_defaults() -> None:
    args = parse_args(["create", "report.md"])
    assert args.command == "create"
    assert args.source == Path("report.md")
    assert args.out is None
    assert args.to == "docx"
    assert args.profile == "report"
    assert args.dialect == "auto"
    assert args.typography is False
    assert args.asset_path == []
    assert args.metadata == []
    assert args.pdf_engine == "direct"
    assert args.keep_docx is False
    assert args.no_validate is False
    assert args.force is False


def test_create_infers_format_from_output() -> None:
    args = parse_args(["create", "report.md", "-o", "report.pdf"])
    assert args.to == "pdf"


def test_create_accepts_matching_format() -> None:
    args = parse_args(["create", "report.md", "-o", "report.PDF", "--to", "pdf"])
    assert args.to == "pdf"


def test_create_rejects_mismatched_format() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["create", "report.md", "-o", "report.pdf", "--to", "docx"])
    assert exc.value.code == ExitCode.USAGE


def test_create_rejects_unknown_extension_without_to() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["create", "report.md", "-o", "report.txt"])
    assert exc.value.code == ExitCode.USAGE


def test_create_parses_options() -> None:
    args = parse_args(
        [
            "create",
            "report.md",
            "--to",
            "pdf",
            "--profile",
            "custom.toml",
            "--dialect",
            "obsidian",
            "--typography",
            "--asset-path",
            "assets",
            "--asset-path",
            "shared",
            "--metadata",
            "title=Lab",
            "--metadata",
            "author=Me",
            "--pdf-engine",
            "docx",
            "--keep-docx",
            "--no-validate",
            "--force",
        ]
    )
    assert args.to == "pdf"
    assert args.profile == "custom.toml"
    assert args.dialect == "obsidian"
    assert args.typography is True
    assert args.asset_path == [Path("assets"), Path("shared")]
    assert args.metadata == [("title", "Lab"), ("author", "Me")]
    assert args.pdf_engine == "docx"
    assert args.keep_docx is True
    assert args.no_validate is True
    assert args.force is True


def test_inspect_requires_view() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["inspect", "report.docx"])
    assert exc.value.code == ExitCode.USAGE


def test_inspect_parses_options() -> None:
    args = parse_args(
        [
            "inspect",
            "report.docx",
            "--view",
            "tables",
            "--table",
            "2",
            "--select",
            "tables.2.rows",
            "--max-items",
            "10",
            "--json",
        ]
    )
    assert args.view == "tables"
    assert args.table == 2
    assert args.select == "tables.2.rows"
    assert args.max_items == 10
    assert args.json is True


def test_deps_parses() -> None:
    args = parse_args(["deps", "--json"])
    assert args.command == "deps"
    assert args.json is True


def test_profiles_show_parses() -> None:
    args = parse_args(["profiles", "show", "report", "--json"])
    assert args.command == "profiles"
    assert args.profiles_command == "show"
    assert args.name == "report"
    assert args.json is True


def test_profiles_requires_subcommand() -> None:
    with pytest.raises(SystemExit) as exc:
        parse_args(["profiles"])
    assert exc.value.code == ExitCode.USAGE


def test_version_command_human(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["version"])
    assert code == ExitCode.OK
    output = capsys.readouterr().out
    assert f"docmux {__version__}" in output
    assert "md/1" in output
    assert "manifest/1" in output


def test_version_command_json(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["version", "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "version"
    assert payload["ok"] is True
    result = payload["result"]
    assert result["version"] == __version__
    assert result["contracts"] == {
        "md": "md/1",
        "manifest": "manifest/1",
        "cli": "cli/1",
        "profile": "profile/1",
    }


def test_version_command_quiet(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["version", "--quiet"])
    assert code == ExitCode.OK
    captured = capsys.readouterr()
    assert captured.out == ""
    assert captured.err == ""


def test_unimplemented_command_reports_and_fails(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["edit", "in.docx", "-o", "out.docx", "--replace", "a=>b"])
    assert code == ExitCode.NOT_IMPLEMENTED
    assert "not implemented yet" in capsys.readouterr().err
