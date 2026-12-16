from __future__ import annotations

import hashlib
import json
import mimetypes
import shutil
import subprocess
import tempfile
import time
from collections.abc import Mapping, Sequence
from contextlib import suppress
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from docmux.adapters import Adapter, ReadOptions
from docmux.build.parse import parse_markdown
from docmux.build.profile import load_profile
from docmux.build.render import make_writer
from docmux.checks import CheckReport, check_target
from docmux.contracts import MANIFEST_SCHEMA
from docmux.deps import DependencyCheck, collect_deps
from docmux.dispatch import build_registry, detect_format, select_adapter
from docmux.edit import edit as edit
from docmux.errors import (
    CorruptDocument,
    DependencyMissing,
    DocmuxError,
    UnsupportedFormat,
    ValidationFailed,
)
from docmux.export_pdf import export_pdf_direct, export_pdf_word
from docmux.locators import load_locators, write_locators
from docmux.losses import make_loss
from docmux.model import Asset, BuildResult, Document, Locator, Loss, Manifest
from docmux.transforms.markdown import apply_typography, preprocess_markdown
from docmux.transforms.stats import compute_stats
from docmux.version import __version__
from docmux.views import inspect_docx as inspect_docx

CREATE_TARGETS = ("docx", "html", "odt", "rtf", "epub", "pptx", "pdf")
IMAGES_MODES = ("all", "hybrid", "none")


def _normalize_images(value: bool | str) -> str:
    if isinstance(value, bool):
        return "hybrid" if value else "none"
    mode = str(value).strip().lower()
    if mode not in IMAGES_MODES:
        raise DocmuxError(
            f"unknown images mode: {value}",
            hint="use --images all|hybrid|none",
        )
    return mode


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _null_coverage() -> dict[str, Any]:
    return {"pages": None, "pages_with_text": None, "slides": None, "sheets": None}


def _loss_to_dict(loss: Loss) -> dict[str, Any]:
    data: dict[str, Any] = {
        "code": loss.code,
        "severity": loss.severity,
        "count": loss.count,
        "where": loss.where,
        "message": loss.message,
    }
    if loss.hint is not None:
        data["hint"] = loss.hint
    return data


def _loss_from_dict(data: dict[str, Any]) -> Loss:
    return Loss(
        code=str(data["code"]),
        severity=str(data["severity"]),
        count=int(data.get("count", 1)),
        where=data.get("where"),
        message=str(data.get("message", "")),
        hint=data.get("hint"),
    )


def manifest_to_dict(manifest: Manifest) -> dict[str, Any]:
    return {
        "schema": manifest.schema,
        "generator": manifest.generator,
        "source": manifest.source,
        "adapter": manifest.adapter,
        "output": manifest.output,
        "coverage": manifest.coverage,
        "stats": manifest.stats,
        "losses": [_loss_to_dict(loss) for loss in manifest.losses],
        "warnings": list(manifest.warnings),
        "timing_ms": manifest.timing_ms,
        "created": manifest.created,
    }


def manifest_from_dict(data: dict[str, Any]) -> Manifest:
    if data.get("schema") != MANIFEST_SCHEMA:
        raise ValueError("unsupported manifest schema")
    return Manifest(
        schema=MANIFEST_SCHEMA,
        generator=dict(data.get("generator") or {}),
        source=dict(data.get("source") or {}),
        adapter=dict(data.get("adapter") or {}),
        output=dict(data.get("output") or {}),
        coverage=dict(data.get("coverage") or {}),
        stats=dict(data.get("stats") or {}),
        losses=[_loss_from_dict(item) for item in data.get("losses") or []],
        warnings=[str(item) for item in data.get("warnings") or []],
        timing_ms=int(data.get("timing_ms") or 0),
        created=str(data.get("created") or ""),
    )


def _options_snapshot(
    *,
    quality: str,
    pages: str | None,
    slides: str | None,
    sheets: tuple[str, ...] | None,
    images: str,
    track_changes: str,
    encoding: str,
    vault: Path | None,
    timeout: int,
    max_pages: int,
    max_rows: int,
    assets: str,
    ocr: str,
    ocr_lang: str,
) -> dict[str, Any]:
    return {
        "quality": quality,
        "pages": pages,
        "slides": slides,
        "sheets": list(sheets) if sheets is not None else None,
        "images": images,
        "track_changes": track_changes,
        "encoding": encoding,
        "vault": str(vault) if vault is not None else None,
        "timeout": timeout,
        "max_pages": max_pages,
        "max_rows": max_rows,
        "assets": assets,
        "ocr": ocr,
        "ocr_lang": ocr_lang,
    }


def _load_existing(path: Path) -> Manifest | None:
    if not path.is_file():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            return None
        return manifest_from_dict(data)
    except (OSError, ValueError, KeyError, TypeError):
        return None


def _compatible(
    manifest: Manifest,
    source_name: str,
    digest: str,
    adapter: Adapter,
    options: dict[str, Any],
) -> bool:
    source = manifest.source
    meta = manifest.adapter
    return (
        source.get("sha256") == digest
        and source.get("path") == source_name
        and meta.get("name") == adapter.name
        and meta.get("version") == adapter.version
        and meta.get("options") == options
    )


def _outputs_modified(manifest: Manifest, out_dir: Path) -> bool:
    md_name = manifest.output.get("md")
    md_digest = manifest.output.get("md_sha256")
    if not isinstance(md_name, str) or not isinstance(md_digest, str):
        return True
    md_path = out_dir / md_name
    if not md_path.is_file() or _sha256(md_path) != md_digest:
        return True
    hashes = manifest.output.get("assets_sha256") or {}
    for item in manifest.output.get("assets") or []:
        rel = str(item)
        path = out_dir / rel
        expected = hashes.get(rel)
        if not path.is_file() or not isinstance(expected, str) or _sha256(path) != expected:
            return True
    locators_name = manifest.output.get("locators")
    if locators_name is not None:
        locators_digest = manifest.output.get("locators_sha256")
        if not isinstance(locators_name, str) or not isinstance(locators_digest, str):
            return True
        locators_path = out_dir / locators_name
        if not locators_path.is_file() or _sha256(locators_path) != locators_digest:
            return True
    return False


def _assets_from_manifest(manifest: Manifest, out_dir: Path) -> list[Asset]:
    assets: list[Asset] = []
    for item in manifest.output.get("assets") or []:
        rel = Path(str(item))
        media_type = mimetypes.guess_type(rel.name)[0] or "application/octet-stream"
        assets.append(
            Asset(
                name=rel.name,
                path=out_dir / rel,
                media_type=media_type,
            )
        )
    return assets


def _locators_from_existing(manifest: Manifest, out_dir: Path) -> tuple[Locator, ...]:
    locators_name = manifest.output.get("locators")
    if not isinstance(locators_name, str):
        return ()
    try:
        return load_locators(out_dir / locators_name)
    except (OSError, ValueError):
        return ()


def _document_from_existing(manifest: Manifest, out_dir: Path, source: Path) -> Document:
    md_name = str(manifest.output["md"])
    md = (out_dir / md_name).read_text(encoding="utf-8")
    return Document(
        md=md,
        assets=_assets_from_manifest(manifest, out_dir),
        manifest=manifest,
        path=source,
        out=out_dir,
        skipped=True,
        locators=_locators_from_existing(manifest, out_dir),
    )


def read(
    source: str | Path,
    *,
    out: str | Path | None = None,
    assets: str = "assets",
    adapter: str = "auto",
    quality: str = "standard",
    pages: str | None = None,
    slides: str | None = None,
    sheets: Sequence[str] | None = None,
    images: bool | str = "hybrid",
    track_changes: str = "accept",
    encoding: str = "auto",
    vault: str | Path | None = None,
    timeout: int = 300,
    max_pages: int = 500,
    max_rows: int = 5000,
    ocr: str = "auto",
    ocr_lang: str = "rus+eng",
    force: bool = False,
) -> Document:
    started = time.perf_counter()
    src = Path(source).expanduser().resolve()
    if not src.exists():
        raise DocmuxError(f"input file not found: {source}", hint="check the path")
    if not src.is_file():
        raise DocmuxError(f"input is not a file: {source}", hint="pass a document file")
    out_dir = Path(out).expanduser().resolve() if out is not None else src.parent / src.stem
    if out_dir.exists() and not out_dir.is_dir():
        raise DocmuxError(f"output path is not a directory: {out_dir}")
    assets_name = assets.strip() or "assets"

    fmt = detect_format(src)
    registry = build_registry()
    adapter_obj, warnings = select_adapter(registry, src, fmt, name=adapter, quality=quality)

    sheets_tuple = tuple(sheets) if sheets else None
    vault_path = Path(vault).expanduser().resolve() if vault is not None else None
    images_mode = _normalize_images(images)
    options = _options_snapshot(
        quality=quality,
        pages=pages,
        slides=slides,
        sheets=sheets_tuple,
        images=images_mode,
        track_changes=track_changes,
        encoding=encoding,
        vault=vault_path,
        timeout=timeout,
        max_pages=max_pages,
        max_rows=max_rows,
        assets=assets_name,
        ocr=ocr,
        ocr_lang=ocr_lang,
    )
    digest = _sha256(src)
    manifest_path = out_dir / "manifest.json"

    if not force:
        existing = _load_existing(manifest_path)
        if existing is not None:
            if not _compatible(existing, src.name, digest, adapter_obj, options):
                raise DocmuxError(
                    f"output directory already contains a different manifest: {out_dir}",
                    hint="use --force to overwrite",
                )
            if _outputs_modified(existing, out_dir):
                raise DocmuxError(
                    "md or assets were modified after reading",
                    hint="use --force to re-read and overwrite",
                )
            return _document_from_existing(existing, out_dir, src)
        if out_dir.exists() and any(out_dir.iterdir()):
            raise DocmuxError(
                f"output directory is not empty: {out_dir}",
                hint="use --force to overwrite",
            )

    out_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = out_dir / assets_name
    if assets_dir.exists():
        shutil.rmtree(assets_dir)
    assets_dir.mkdir(parents=True, exist_ok=True)

    read_options = ReadOptions(
        quality=quality,
        pages=pages,
        slides=slides,
        sheets=sheets_tuple,
        images=images_mode,
        track_changes=track_changes,
        encoding=encoding,
        vault=vault_path,
        timeout=timeout,
        max_pages=max_pages,
        max_rows=max_rows,
        assets_dir=assets_dir,
        assets_name=assets_name,
        format=fmt,
        ocr=ocr,
        ocr_lang=ocr_lang,
    )
    result = adapter_obj.read(src, read_options)
    md_text = result.md
    stats = compute_stats(md_text)
    losses = list(result.manifest.losses)
    all_warnings = [*warnings, *result.manifest.warnings]
    if stats["headings"] == 0:
        losses.append(
            make_loss(
                "headings.none",
                message=f"{fmt}: no headings found; markdown structure is flat",
            )
        )

    md_name = f"{src.stem}.md"
    (out_dir / md_name).write_text(md_text, encoding="utf-8", newline="\n")
    locators_path = out_dir / "locators.json"
    locators_path.unlink(missing_ok=True)
    if result.locators:
        write_locators(locators_path, result.locators)
    asset_paths = [f"{assets_name}/{asset.name}" for asset in result.assets]
    output: dict[str, Any] = {
        "md": md_name,
        "md_sha256": hashlib.sha256(md_text.encode("utf-8")).hexdigest(),
        "assets": asset_paths,
        "assets_sha256": {
            rel: _sha256(asset.path) for rel, asset in zip(asset_paths, result.assets, strict=True)
        },
    }
    if result.locators:
        output["locators"] = "locators.json"
        output["locators_sha256"] = _sha256(locators_path)
    renamed = result.manifest.output.get("assets_renamed")
    if renamed:
        output["assets_renamed"] = renamed

    adapter_meta = {
        "name": adapter_obj.name,
        "version": adapter_obj.version,
        "quality": quality,
        "options": options,
    }
    manifest = Manifest(
        schema=MANIFEST_SCHEMA,
        generator={"name": "docmux", "version": __version__},
        source={
            "path": src.name,
            "sha256": digest,
            "bytes": src.stat().st_size,
            "format": fmt,
        },
        adapter=adapter_meta,
        output=output,
        coverage=result.manifest.coverage or _null_coverage(),
        stats=stats,
        losses=losses,
        warnings=all_warnings,
        timing_ms=int((time.perf_counter() - started) * 1000),
        created=datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
    )
    manifest_path.write_text(
        json.dumps(manifest_to_dict(manifest), ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    return Document(
        md=md_text,
        assets=result.assets,
        manifest=manifest,
        path=src,
        out=out_dir,
        skipped=False,
        locators=result.locators,
    )


def _build_docx(
    markdown_text: str,
    profile: str,
    base_dirs: list[Path],
    metadata: Mapping[str, str] | None,
    out_path: Path,
    validate: bool,
) -> tuple[list[Loss], list[str]]:
    loaded_profile = load_profile(profile)
    ast = parse_markdown(markdown_text)
    writer = make_writer(loaded_profile, base_dirs, dict(metadata) if metadata else None)
    writer.render(ast.get("blocks", []))
    writer.save(out_path)
    losses = list(writer.losses)
    warnings = list(writer.warnings)
    if validate:
        from docx import Document as DocxDocument

        try:
            DocxDocument(str(out_path))
        except Exception as exc:
            with suppress(OSError):
                out_path.unlink()
            raise ValidationFailed(f"docx validation failed: {exc}") from None
    return losses, warnings


def _run_pandoc_target(markdown_text: str, target: str, out_path: Path, base_dir: Path) -> None:
    with tempfile.TemporaryDirectory(prefix="docmux-create-") as temp_name:
        temp_md = Path(temp_name) / "input.md"
        temp_md.write_text(markdown_text, encoding="utf-8")
        out_path.parent.mkdir(parents=True, exist_ok=True)
        command = [
            "pandoc",
            str(temp_md),
            "-t",
            target,
            "-o",
            str(out_path),
            "--resource-path",
            str(base_dir),
        ]
        if target == "html":
            command += ["--standalone", "--mathml", "--embed-resources"]
        try:
            proc = subprocess.run(
                command,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=120,
            )
        except FileNotFoundError:
            raise DependencyMissing(
                "pandoc not found", hint="install pandoc 3.1 or newer"
            ) from None
        except subprocess.TimeoutExpired:
            raise DocmuxError("pandoc timed out while building the document") from None
        if proc.returncode != 0:
            detail = proc.stderr.strip().splitlines()
            tail = detail[-1] if detail else f"exit code {proc.returncode}"
            raise CorruptDocument(f"pandoc failed to build {target}: {tail}")


def create(
    source: str | Path,
    *,
    out: str | Path | None = None,
    to: str | None = None,
    profile: str = "report",
    dialect: str = "auto",
    typography: bool = False,
    asset_path: Sequence[str | Path] | None = None,
    metadata: Mapping[str, str] | None = None,
    pdf_engine: str = "direct",
    keep_docx: bool = False,
    validate: bool = True,
    force: bool = False,
) -> BuildResult:
    src = Path(source).expanduser().resolve()
    if not src.exists():
        raise DocmuxError(f"input file not found: {source}", hint="check the path")
    if not src.is_file():
        raise DocmuxError(f"input is not a file: {source}", hint="pass a markdown file")

    out_path = Path(out).expanduser().resolve() if out is not None else None
    target = to.lower() if to is not None else ""
    if not target:
        suffix = out_path.suffix.lower().lstrip(".") if out_path is not None else ""
        target = suffix or "docx"
    if target not in CREATE_TARGETS:
        raise UnsupportedFormat(f"unsupported output format: {target}")
    if target == "pdf" and pdf_engine not in {"direct", "docx"}:
        raise DocmuxError(
            f"unknown pdf engine: {pdf_engine}",
            hint="use --pdf-engine direct or --pdf-engine docx",
        )
    if out_path is None:
        out_path = src.with_suffix(f".{target}")
    elif out_path.suffix.lower().lstrip(".") != target:
        raise DocmuxError(f"--to {target} does not match output extension '{out_path.suffix}'")
    if out_path.exists() and not force:
        raise DocmuxError(
            f"output file already exists: {out_path}", hint="use --force to overwrite"
        )

    try:
        raw = src.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError) as exc:
        raise CorruptDocument(f"cannot read markdown source: {exc}") from None

    markdown_text, losses = preprocess_markdown(raw, dialect=dialect, base_dir=src.parent)
    if typography:
        markdown_text = apply_typography(markdown_text)
    warnings: list[str] = []
    base_dirs = [src.parent]
    for extra in asset_path or []:
        base_dirs.append(Path(extra).expanduser().resolve())

    if target == "docx":
        docx_losses, docx_warnings = _build_docx(
            markdown_text, profile, base_dirs, metadata, out_path, validate
        )
        losses.extend(docx_losses)
        warnings.extend(docx_warnings)
    elif target == "pdf":
        loaded_profile = load_profile(profile)
        if pdf_engine == "docx":
            with tempfile.TemporaryDirectory(prefix="docmux-pdfdocx-") as temp_name:
                temp_docx = Path(temp_name) / f"{src.stem}.docx"
                docx_losses, docx_warnings = _build_docx(
                    markdown_text, profile, base_dirs, metadata, temp_docx, validate
                )
                export_pdf_word(temp_docx, out_path)
                losses.extend(docx_losses)
                warnings.extend(docx_warnings)
                if keep_docx:
                    shutil.copyfile(temp_docx, out_path.with_suffix(".docx"))
        else:
            export_pdf_direct(markdown_text, out_path, src.parent, loaded_profile)
    else:
        _run_pandoc_target(markdown_text, target, out_path, src.parent)

    return BuildResult(
        path=out_path,
        format=target,
        pages=None,
        stats=compute_stats(markdown_text),
        losses=losses,
    )


def deps() -> list[DependencyCheck]:
    return collect_deps()


def check(
    target: str | Path,
    *,
    only: Sequence[str] | None = None,
    profile: str | None = None,
    max_findings: int = 100,
    warnings_as_errors: bool = False,
) -> CheckReport:
    return check_target(
        target,
        only=only,
        profile=profile,
        max_findings=max_findings,
        warnings_as_errors=warnings_as_errors,
    )
