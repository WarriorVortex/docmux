# docmux

Convert documents into readable Markdown with assets and a manifest, then build
docx, html, odt, rtf, epub, pptx and pdf from Markdown.

**Status:** pre-1.0 (`0.9.1.dev0`). All core commands are implemented and
covered by tests, but contracts and behavior may still change before the 1.0
release.

## Features

| Command | Purpose |
|---|---|
| `read` | Convert docx, odt, html/htm, rtf, epub, pptx, xlsx, pdf and md to Markdown, `assets/`, `manifest.json` and optional `locators.json` |
| `create` | Build docx, html, odt, rtf, epub, pptx and pdf from Markdown |
| `check` | Validate integrity, Markdown dialect and docx formatting (profile) |
| `inspect` | Inspect docx structure, styles, layout, tables, media and math |
| `edit` | Edit existing docx files in place or to a new file without rebuilding |
| `deps` | Check external tools and optional dependencies |
| `profiles` | Show built-in and custom formatting profiles |
| `version` | Print package and contract versions |

Supported read formats:

- docx, odt, html/htm, rtf, epub, md — via pandoc;
- pdf — via pdfplumber, with optional docling layout extraction (`[pdf-layout]`)
  and OCR for scanned pages (`[ocr]`);
- pptx — via python-pptx;
- xlsx — via openpyxl.

Generated outputs:

- `read`: `<stem>.md`, `assets/`, `manifest.json`, optional `locators.json`
  (page/slide/sheet line ranges for PDF, PPTX and XLSX);
- `create`: the requested document format;
- `check`: a validation report (`--json` for machine-readable output);
- `edit`: a new docx or an updated file with a `.bak` backup.

## Requirements

- Python 3.11 or newer;
- pandoc 3.1 or newer on `PATH` (required);
- optional: Chrome, Chromium or Edge for direct PDF output;
- optional: Microsoft Word on Windows for `--pdf-engine docx`;
- optional: Tesseract with language data (`eng`, `rus`, ...) for OCR;
- optional: docling for `--quality high` PDF extraction.

Tesseract is not bundled. Install it with your OS package manager or the
Windows installer, and install the Python wrapper with the `[ocr]` extra.

Verify the environment after installation:

```powershell
docmux deps
docmux deps --json
```

## Installation from source

```powershell
git clone <repository-url> docmux
cd docmux
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -e .
```

On Linux or macOS, activate the virtual environment instead:

```sh
git clone <repository-url> docmux
cd docmux
python3 -m venv .venv
. .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -e .
```

Optional extras can be combined as needed:

```powershell
.\.venv\Scripts\python.exe -m pip install -e ".[ocr]"
.\.venv\Scripts\python.exe -m pip install -e ".[pdf-layout]"
.\.venv\Scripts\python.exe -m pip install -e ".[ocr,pdf-layout]"
```

Install pandoc separately if it is not already available:

- Windows: `choco install pandoc` or `winget install JohnMacFarlane.Pandoc`;
- Debian/Ubuntu: `sudo apt install pandoc`;
- macOS: `brew install pandoc`.

## Quick start

```powershell
# Read any supported document
docmux read lecture.pdf -o out/lecture
docmux read report.docx -o out/report

# Build documents from Markdown
docmux create report.md -o report.docx --profile report
docmux create report.md --to html -o report.html
docmux create report.md -o report.pdf
docmux create report.md -o report.pdf --pdf-engine docx --keep-docx

# Validate a document, Markdown file or hub directory
docmux check report.docx --profile report
docmux check report.md
docmux check out/lecture

# Inspect a docx
docmux inspect report.docx --view structure --json
docmux inspect report.docx --view tables --table 2 --json

# Edit a docx without rebuilding it
docmux edit in.docx -o out.docx --margins 2.5/2.0/1.0/2.0 --dry-run
docmux edit in.docx -o out.docx --replace "old=>new" --table-borders all=0.5pt
docmux edit in.docx --in-place --repeat-header 1=on

# Environment and version
docmux profiles show report --json
docmux version --json
```

`read` is idempotent: a repeated run with unchanged inputs reports
`up_to_date: true`, uses SHA-256 checksums in `manifest.json`, and does not
rewrite the output. Existing outputs are not overwritten without `--force`.

## Command overview

### `read`

```text
docmux read SOURCE [-o DIR] [--assets NAME] [--adapter NAME]
  [--quality standard|high] [--pages RANGE] [--slides RANGE] [--sheets LIST]
  [--images all|hybrid|none] [--no-images] [--track-changes accept|all|reject]
  [--encoding auto|utf-8|cp1251]
  [--ocr auto|on|off] [--ocr-lang LANGS] [--vault DIR]
  [--timeout SEC] [--max-pages N] [--max-rows N] [--force]
```

- With no `-o`, output goes to `<source directory>/<stem>/`.
- `--images hybrid` (default) extracts content images and skips repeated full-page
  backgrounds (`images.background`); image-only pages are treated as content.
- `--images all` extracts every image object, including full-page images and
  backgrounds; `--images none` (or `--no-images`) disables extraction and records
  `images.disabled` with the number of images that were not extracted.
- The selected mode is stored in `manifest.adapter.options.images` and is part
  of cache compatibility.
- `--quality high` enables docling for PDF input when `[pdf-layout]` is installed.
- `--ocr auto` (default) runs Tesseract on PDF pages that have no text layer
  when the engine is available; `--ocr on` requires it; `--ocr off` disables it.
- OCR uses `--psm 6` by default. Set `DOCMUX_OCR_PSM=3` for pages with columns.
- Tesseract is located through `DOCMUX_TESSERACT`, `PATH`, and common install
  locations.
- For PDF, PPTX and XLSX, `read` also writes `locators.json`
  (`docmux/locators/1`) with 1-based inclusive line ranges for each page, slide
  or sheet. Markdown is not changed; `check` and `create` ignore the sidecar.
- Losses and warnings are recorded in the terminal summary and `manifest.json`.

### `create`

```text
docmux create SOURCE.md [-o OUT] [--to docx|html|odt|rtf|epub|pptx|pdf]
  [--profile NAME|PATH] [--dialect auto|gfm|obsidian|authoring]
  [--typography] [--asset-path DIR]... [--metadata K=V]...
  [--pdf-engine direct|docx] [--keep-docx] [--no-validate] [--force]
```

- The output format comes from `-o` or `--to`; the default is `docx`.
- docx is rendered with the built-in renderer and profile `report`: A4, margins
  2.5/1.0/2.0/2.0 cm, Times New Roman 12, italic captions, formula conversion
  via math2docx/OMML, real Word footnotes (`word/footnotes.xml`), and images
  and tables in reading order.
- html, odt, rtf, epub and pptx are produced through pandoc.
- `--to pdf` supports two engines:
  - `--pdf-engine direct` (default): pandoc HTML + MathML, CSS from the
    profile, printed by Chrome, then Chromium, then Edge;
  - `--pdf-engine docx`: build docx and export through Microsoft Word COM on
    Windows (PowerShell); `--keep-docx` keeps the intermediate docx.
- `--profile` applies to docx and pdf; other formats emit a warning.
- The default profile is `report`.

### `check`

```text
docmux check TARGET [--only LEVELS] [--profile NAME|PATH]
  [--max-findings N] [--warnings-as-errors] [--json] [--quiet]
```

- `TARGET` is a `.docx`, a `.md`, or a hub directory.
- `LEVELS` are `integrity`, `dialect`, `format` (comma-separated or repeated).
- `--profile` enables docx formatting checks.
- Exit codes: `0` clean, `3` warnings, `6` validation errors.

### `inspect`

```text
docmux inspect FILE --view structure|styles|layout|tables|media|math
  [--select PATH] [--table N] [--max-items N] [--json] [--quiet]
```

- `--select` addresses nested fields by keys and 1-based indexes, for example
  `tables.1.cells.1.text`.
- `--table N` is available for `--view tables`.
- `--max-items` limits rendered list length (default 50).

### `edit`

```text
docmux edit SOURCE (-o OUT | --in-place)
  [--margins L/T/R/B] [--image-width N=WIDTH]...
  [--table-borders N=P|all=P]... [--repeat-header N=on|off]...
  [--replace OLD=>NEW]... [--font STYLE=FAMILY,SIZE[,bold][,italic]]...
  [--dry-run] [--no-backup] [--no-validate] [--profile NAME|PATH]
  [--json] [--quiet]
```

- Only the specified nodes are changed; everything else is preserved.
- Operations are applied in order: fonts, margins, tables, images, text.
- `--image-width N=12cm` or `N=300px` (1-based image index).
- `--table-borders 2=0.5pt` or `all=0.5pt`.
- `--repeat-header 1=on` or `1=off`.
- `--replace OLD=>NEW` searches within a paragraph, including text split across
  runs.
- `--font "Heading 1=Times New Roman,16,bold"` sets family, size and optional
  `bold`/`italic` flags.
- `--dry-run` prints the plan without writing.
- `--in-place` creates `SOURCE.bak` unless `--no-backup` is given.
- The result is validated before writing; on failure the file is not changed.

### `deps`, `profiles`, `version`

- `docmux deps [--json]` checks pandoc, browser, Word, docling and Tesseract.
  Missing required tools return exit code `4`.
- `docmux profiles show NAME [--json]` prints the built-in `report` profile or a
  custom TOML profile path.
- `docmux version [--json]` prints the package version and contract versions.

## Markdown dialect (`md/1`)

docmux uses a documented Markdown dialect (`md/1`): GitHub Flavored Markdown
plus selected Obsidian extensions, with explicit rules:

- math is written only as `$...$` (inline) and `$$...$$` (display);
- headings are taken only from real `Heading 1..N` styles, not heuristics;
- if a document has no headings, `read` emits the `headings.none` warning and
  produces flat Markdown;
- losses are stable codes recorded in `manifest.json` (for example
  `pdf.ocr`, `images.disabled`, `images.background`, `headings.none`).

## Contracts and versioning

The package follows Semantic Versioning while contracts are versioned
independently:

| Contract | Version | Purpose |
|---|---|---|
| `md` | `md/1` | Markdown dialect |
| `manifest` | `manifest/1` | `manifest.json` schema |
| `cli` | `cli/1` | `--json` output envelope |
| `profile` | `profile/1` | formatting profile schema |

Version is stored in one place: `src/docmux/version.py`. Incompatible contract
changes require a new contract number (for example `md/2`).

Every command supports `--json` (envelope `docmux/cli/1`), `--quiet` and
`--verbose` where applicable. `--json` and `--quiet` are mutually exclusive.

## Exit codes

| Code | Meaning |
|---|---|
| `0` | Success |
| `2` | Invalid arguments or unsupported format |
| `3` | Success with warnings (check `losses`) |
| `4` | Missing dependency or profile |
| `5` | Corrupt or unreadable input |
| `6` | Validation failed |

## Environment variables

| Variable | Purpose |
|---|---|
| `DOCMUX_BROWSER` | Path to Chrome/Chromium/Edge for direct PDF output |
| `DOCMUX_TESSERACT` | Path to the Tesseract binary for OCR |
| `DOCMUX_OCR_PSM` | Tesseract page segmentation mode (default `6`; use `3` for columns) |

## PDF and OCR details

- Direct PDF uses Chrome first, then Chromium, then Edge. If no browser is
  found, the command reports a dependency error.
- PDF through docx requires Microsoft Word and Windows (PowerShell COM); it
  does not require Python COM packages.
- OCR uses Tesseract via `pytesseract`; Tesseract installed outside `PATH` is
  discovered automatically on Windows, Linux and macOS, or can be pointed to
  with `DOCMUX_TESSERACT`.
- OCR output records the `pdf.ocr` information loss; always verify recognized
  text manually.

## Agent skill

The repository includes an agent skill in `skills/docs/` (`SKILL.md` and
`references/`) and a POSIX installer. There is no `skill` command inside
docmux.

```sh
# OpenCode
sh skills/install.sh "$HOME/.config/opencode/skills"

# Claude Code
sh skills/install.sh "$HOME/.claude/skills"

# Any other agent skill directory
sh skills/install.sh /path/to/agent/skills

# Overwrite an existing skill
sh skills/install.sh --force "$HOME/.config/opencode/skills"
```

The installer copies `skills/docs` to `<TARGET_DIR>/docs`. Without `--force` it
does not overwrite an existing skill. On Windows, run it from Git Bash or
MSYS2.

## Development

```powershell
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\python.exe -m pytest
.\.venv\Scripts\python.exe -m ruff check .
.\.venv\Scripts\python.exe -m mypy
```

- `mypy` runs in strict mode over `src/docmux`.
- `ruff` checks `src` and `tests`.
- GitHub Actions runs lint, type checks and tests on Ubuntu and Windows with
  Python 3.11, 3.12 and 3.13 (`.github/workflows/ci.yml`).
- To build a wheel locally:

```powershell
.\.venv\Scripts\python.exe -m pip wheel . --no-deps -w dist
```

The wheel includes `src/docmux/profiles/report.toml` and `py.typed`. The agent
skill lives in `skills/` and is installed from the repository with
`skills/install.sh`.

## Known limitations

- Version is still pre-1.0 (`0.9.1.dev0`); APIs and contracts may change before
  `1.0.0`.
- The `docling` extra is optional and is not installed by default; PDF layout
  extraction without it uses pdfplumber heuristics.
- Direct PDF requires a Chromium-based browser; `--pdf-engine docx` requires
  Microsoft Word on Windows.
- OCR requires an external Tesseract installation and language data, and
  recognition quality depends on scan quality.
- There is no PyPI release yet; install from the GitHub repository.

## License

MIT — see [LICENSE](LICENSE).
