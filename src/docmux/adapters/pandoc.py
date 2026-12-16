from __future__ import annotations

import re
import subprocess
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import unquote

from docmux.adapters.base import ReadOptions
from docmux.adapters.md import NULL_COVERAGE
from docmux.errors import CorruptDocument, DependencyMissing, DocmuxError
from docmux.losses import make_loss
from docmux.model import Document, Loss, Manifest
from docmux.transforms.assets import AssetSink
from docmux.transforms.html_tables import convert_html_tables

PANDOC_FORMATS = frozenset({"docx", "odt", "html", "htm", "rtf", "epub"})
IMG_TAG_RE = re.compile(r"<img\b([^>]*?)/?>", re.IGNORECASE | re.DOTALL)
MD_IMAGE_RE = re.compile(r"!\[([^\]]*)\]\(([^)\s]+)\)")


def _detect_pandoc_version() -> str | None:
    try:
        proc = subprocess.run(
            ["pandoc", "--version"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
        )
    except (OSError, subprocess.TimeoutExpired):
        return None
    if proc.returncode != 0:
        return None
    first = proc.stdout.splitlines()[0] if proc.stdout else ""
    match = re.search(r"(\d+)\.(\d+)(?:\.(\d+))?", first)
    return match.group(0) if match else None


def _version_tuple(version: str) -> tuple[int, ...]:
    return tuple(int(part) for part in version.split("."))


def _reader_for(suffix: str) -> str:
    suffix = suffix.lower().lstrip(".")
    if suffix == "htm":
        return "html"
    return suffix


def _index_media(media_dir: Path) -> dict[str, Path]:
    index: dict[str, Path] = {}
    if media_dir.exists():
        for item in media_dir.rglob("*"):
            if item.is_file():
                index.setdefault(item.name, item)
    return index


def _resolve_media(src: str, index: dict[str, Path]) -> Path | None:
    for candidate_text in (src, unquote(src)):
        candidate = Path(candidate_text)
        if candidate.is_file():
            return candidate
    return index.get(Path(unquote(src)).name)


def _rewrite_images(
    md: str,
    media_dir: Path,
    sink: AssetSink,
    options: ReadOptions,
) -> tuple[str, int, int, int]:
    index = _index_media(media_dir)
    skipped = 0
    missing = 0

    def replace_tag(match: re.Match[str]) -> str:
        nonlocal skipped, missing
        attrs = match.group(1)
        src_match = re.search(r'src="([^"]+)"', attrs)
        if src_match is None:
            return match.group(0)
        src = src_match.group(1)
        if options.images == "none":
            skipped += 1
            return ""
        target = _resolve_media(src, index)
        if target is None:
            missing += 1
            return ""
        alt_match = re.search(r'alt="([^"]*)"', attrs)
        alt = alt_match.group(1) if alt_match else ""
        ref = sink.add_file(target, original=target.name)
        return f"![{alt}]({ref})" if ref else ""

    md = IMG_TAG_RE.sub(replace_tag, md)

    external = 0

    def replace_md_image(match: re.Match[str]) -> str:
        nonlocal skipped, missing, external
        alt, src = match.group(1), match.group(2)
        if src.startswith(("http://", "https://", "data:")):
            if src.startswith("data:"):
                return match.group(0)
            external += 1
            return match.group(0)
        if options.images == "none":
            skipped += 1
            return ""
        target = _resolve_media(src, index)
        if target is None:
            return match.group(0)
        ref = sink.add_file(target, original=target.name)
        return f"![{alt}]({ref})" if ref else match.group(0)

    md = MD_IMAGE_RE.sub(replace_md_image, md)
    md = re.sub(r"\$`([^`\n]+)`\$", r"$\1$", md)
    md = re.sub(r"<sup>(.*?)</sup>", r"^\1^", md)
    md = re.sub(r"<sub>(.*?)</sub>", r"~\1~", md)
    md = convert_html_tables(md)
    md = re.sub(r"\n{3,}", "\n\n", md).strip("\n") + "\n"
    return md, skipped, external, missing


def _docx_losses(path: Path, track_changes: str) -> tuple[list[Loss], list[str]]:
    losses: list[Loss] = []
    warnings: list[str] = []
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            document_xml = archive.read("word/document.xml").decode("utf-8", "ignore")
    except (zipfile.BadZipFile, KeyError, OSError):
        return losses, warnings

    headers = [name for name in names if re.match(r"word/(header|footer)\d*\.xml$", name)]
    if headers:
        losses.append(
            make_loss(
                "headers.footers",
                count=len(headers),
                message="headers and footers are not converted",
            )
        )
    if "word/comments.xml" in names:
        losses.append(make_loss("comments", message="comments are not converted"))
    changes = len(re.findall(r"<w:(?:ins|del)\b", document_xml))
    if changes and track_changes == "all":
        losses.append(
            make_loss(
                "tracked-changes",
                count=changes,
                message="tracked changes are kept as insertion/deletion spans",
            )
        )
    merged = len(re.findall(r"<w:gridSpan\b|<w:vMerge\b", document_xml))
    if merged:
        losses.append(
            make_loss(
                "tables.merged",
                count=merged,
                message="merged table cells are flattened in markdown",
            )
        )
    return losses, warnings


class PandocAdapter:
    name = "pandoc"
    formats = PANDOC_FORMATS
    quality = 0

    def __init__(self) -> None:
        version = _detect_pandoc_version()
        if version is None:
            raise DependencyMissing(
                "pandoc not found",
                hint="install pandoc 3.1 or newer",
            )
        if _version_tuple(version) < (3, 1):
            raise DependencyMissing(
                f"pandoc {version} is too old",
                hint="install pandoc 3.1 or newer",
            )
        self.version = version

    def can_read(self, path: Path) -> bool:
        return True

    def read(self, path: Path, options: ReadOptions) -> Document:
        reader = _reader_for(options.format or path.suffix)
        losses: list[Loss] = []
        warnings: list[str] = []

        with tempfile.TemporaryDirectory(prefix="docmux-") as temp_name:
            temp_dir = Path(temp_name)
            output_md = temp_dir / "out.md"
            media_dir = temp_dir / "media"
            command = [
                "pandoc",
                str(path),
                "-f",
                reader,
                "-t",
                "gfm",
                "--wrap=none",
                "-o",
                str(output_md),
            ]
            if options.images != "none":
                command += ["--extract-media", str(media_dir)]
            if reader == "docx":
                command += ["--track-changes", options.track_changes]
            try:
                proc = subprocess.run(
                    command,
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    timeout=options.timeout,
                )
            except FileNotFoundError:
                raise DependencyMissing(
                    "pandoc not found", hint="install pandoc 3.1 or newer"
                ) from None
            except subprocess.TimeoutExpired:
                raise DocmuxError(
                    f"pandoc timed out after {options.timeout} seconds",
                    hint="increase --timeout",
                ) from None
            if proc.returncode != 0:
                detail = proc.stderr.strip().splitlines()
                tail = detail[-1] if detail else f"exit code {proc.returncode}"
                raise CorruptDocument(f"pandoc failed to read {path.name}: {tail}")
            md = output_md.read_text(encoding="utf-8")
            sink = AssetSink(options.assets_dir, options.assets_name)
            md, skipped, external, missing = _rewrite_images(md, media_dir, sink, options)

        if skipped:
            losses.append(
                make_loss(
                    "images.disabled",
                    count=skipped,
                    message="image extraction is disabled",
                )
            )
        if external:
            losses.append(
                make_loss(
                    "images.external",
                    count=external,
                    message="images are linked from external sources",
                )
            )
        if missing:
            warnings.append(f"{missing} image reference(s) could not be resolved")
        if reader == "docx":
            docx_losses, docx_warnings = _docx_losses(path, options.track_changes)
            losses.extend(docx_losses)
            warnings.extend(docx_warnings)

        output_meta = {"assets_renamed": sink.renamed} if sink.renamed else {}
        manifest = Manifest(
            source={},
            adapter={"name": self.name, "version": self.version, "quality": self.quality},
            output=output_meta,
            coverage=dict(NULL_COVERAGE),
            stats={},
            losses=losses,
            warnings=warnings,
        )
        return Document(md=md, assets=sink.assets, manifest=manifest, path=path)
