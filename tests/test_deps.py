from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

from docmux import api
from docmux.build.profile import load_profile
from docmux.cli import main
from docmux.deps import DependencyCheck, find_browser
from docmux.errors import DocmuxError
from docmux.exit_codes import ExitCode


def test_browser_prefers_chrome(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    if sys.platform != "win32":
        pytest.skip("windows path layout")
    monkeypatch.setattr("docmux.deps.shutil.which", lambda name: None)
    monkeypatch.delenv("DOCMUX_BROWSER", raising=False)
    for name in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        monkeypatch.delenv(name, raising=False)
    chrome = tmp_path / "Google" / "Chrome" / "Application" / "chrome.exe"
    edge = tmp_path / "Microsoft" / "Edge" / "Application" / "msedge.exe"
    chrome.parent.mkdir(parents=True)
    edge.parent.mkdir(parents=True)
    chrome.write_bytes(b"x")
    edge.write_bytes(b"x")
    monkeypatch.setenv("PROGRAMFILES", str(tmp_path))
    assert find_browser() == chrome


def test_browser_override(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    fake = tmp_path / "custom-browser.exe"
    fake.write_bytes(b"x")
    monkeypatch.setenv("DOCMUX_BROWSER", str(fake))
    assert find_browser() == fake


def test_tesseract_override(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from docmux.transforms.ocr import find_tesseract

    fake = tmp_path / "tesseract.exe"
    fake.write_bytes(b"x")
    monkeypatch.setenv("DOCMUX_TESSERACT", str(fake))
    assert find_tesseract() == fake


def test_deps_tesseract_languages(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from docmux import deps

    fake = tmp_path / "tesseract.exe"
    fake.write_bytes(b"x")
    monkeypatch.setattr("docmux.deps.find_tesseract", lambda: fake)

    def fake_run(args: list[str], **kwargs: object) -> subprocess.CompletedProcess[str]:
        if "--list-langs" in args:
            out = 'List of available languages in "tessdata/" (3):\neng\nosd\nrus\n'
        else:
            out = "tesseract 5.4.0\n"
        return subprocess.CompletedProcess(args, 0, stdout=out, stderr="")

    monkeypatch.setattr("docmux.deps.subprocess.run", fake_run)
    monkeypatch.setattr("docmux.deps.importlib.util.find_spec", lambda name: object())
    check = deps._check_tesseract()
    assert check.available is True
    assert check.version == "5.4.0"
    assert check.detail == "languages: eng, rus"


def test_deps_contains_pandoc() -> None:
    checks = api.deps()
    by_name = {check.name: check for check in checks}
    assert {"pandoc", "browser", "word", "docling", "tesseract"} <= set(by_name)
    assert by_name["pandoc"].required is True
    assert by_name["pandoc"].available is True
    assert by_name["browser"].required is False
    assert set(by_name["pandoc"].to_dict()) >= {"name", "required", "available"}


def test_cli_deps_json(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["deps", "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    assert payload["schema"] == "docmux/cli/1"
    assert payload["command"] == "deps"
    assert payload["ok"] is True
    names = [item["name"] for item in payload["result"]["checks"]]
    assert "pandoc" in names


def test_cli_deps_missing_required(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    missing = [DependencyCheck("pandoc", True, False, hint="install pandoc")]
    monkeypatch.setattr("docmux.api.deps", lambda: missing)
    code = main(["deps"])
    assert code == ExitCode.DEPENDENCY
    assert "missing" in capsys.readouterr().out

    code = main(["deps", "--json"])
    assert code == ExitCode.DEPENDENCY
    payload = json.loads(capsys.readouterr().out)
    assert payload["ok"] is False
    assert payload["error"]["code"] == "dependency_missing"


def test_profiles_show_json(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["profiles", "show", "report", "--json"])
    assert code == ExitCode.OK
    payload = json.loads(capsys.readouterr().out)
    profile = payload["result"]["profile"]
    assert profile["page"]["margin_left_cm"] == 2.5
    assert profile["fonts"]["body"] == "Times New Roman"
    assert profile["schema"] == "docmux/profile/1"


def test_profiles_show_human(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["profiles", "show", "report"])
    assert code == ExitCode.OK
    output = capsys.readouterr().out
    assert "[page]" in output
    assert "margin_left_cm = 2.5" in output


def test_profiles_missing(capsys: pytest.CaptureFixture[str]) -> None:
    code = main(["profiles", "show", "absent"])
    assert code == ExitCode.DEPENDENCY
    assert "profile not found" in capsys.readouterr().err


def test_profile_custom_merge(tmp_path: Path) -> None:
    path = tmp_path / "custom.toml"
    path.write_text("[page]\nmargin_left_cm = 3.0\n", encoding="utf-8")
    profile = load_profile(str(path))
    assert profile["page"]["margin_left_cm"] == 3.0
    assert profile["page"]["margin_right_cm"] == 1.0
    assert profile["name"] == "report"


def test_profile_unknown_key(tmp_path: Path) -> None:
    path = tmp_path / "custom.toml"
    path.write_text("[page]\nmystery = 1\n", encoding="utf-8")
    with pytest.raises(DocmuxError, match="unknown profile key"):
        load_profile(str(path))
