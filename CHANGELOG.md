# Changelog

Все значимые изменения проекта. Формат — [Keep a Changelog](https://keepachangelog.com/ru/1.1.0/),
версии — [Semantic Versioning](https://semver.org/lang/ru/).

## [Unreleased]

## [0.11.0.dev0] - 2026-12-16

### Added

- explicit image extraction modes `read --images all|hybrid|none` (API:
  `images` accepts the same values plus legacy `True`/`False`):
  - `hybrid` (default) extracts images from pages without text and full-page
    content images, skipping only repeated full-page background templates;
  - `all` extracts every image object;
  - `none` / `--no-images` disables extraction;
- loss codes `images.disabled` and `images.background`; `images.skipped` remains
  for other extraction failures;
- image mode is stored in `manifest.adapter.options.images` and invalidates
  cached output when changed;
- tests for PDF image-only pages, repeated backgrounds, PPTX `none` mode and
  legacy `images=False`.

### Changed

- version bumped to `0.11.0.dev0`.

## [0.10.0.dev0] - 2026-12-16

### Added

- `read` writes optional `locators.json` (`docmux/locators/1`) for PDF, PPTX
  and XLSX: 1-based inclusive line ranges for pages, slides and sheets with
  optional sheet names;
- `manifest.output` records `locators` and `locators_sha256`; idempotency
  checks include the sidecar;
- tests for page/slide/sheet mappings and locators tamper detection.

### Changed

- version bumped to `0.10.0.dev0`.

## [0.9.1.dev0] - 2026-12-15

### Fixed

- OCR: по умолчанию используется режим Tesseract `--psm 6` — слова больше не
  разрываются ложными пробелами (`телекоммуникационных`, а не
  `телеком муникационных`);
- переопределение режима сегментации переменной `DOCMUX_OCR_PSM` (например,
  `3` для страниц с колонками);
- тесты конфигурации OCR и передачи режима в `pytesseract`.

### Changed

- версия пакета повышена до `0.9.1.dev0`.

## [0.9.0.dev0] - 2026-12-15

### Added

- OCR: Tesseract автоматически ищется в `PATH` и типовых местах установки
  (Windows: `Program Files`, `Program Files (x86)`, `LocalAppData`);
- переменная `DOCMUX_TESSERACT` задаёт путь к бинарнику Tesseract;
- `pytesseract` настраивается на найденный бинарник без ручного добавления в `PATH`;
- проверен реальный OCR сканированного pdf с русским и английским текстом;
- тесты поиска Tesseract по `DOCMUX_TESSERACT` и разбора списка языков.

### Fixed

- `deps`: список языков Tesseract больше не теряет первый язык (`eng`).

### Changed

- версия пакета повышена до `0.9.0.dev0`.

## [0.8.1.dev0] - 2026-12-15

### Fixed

- pdf: пустые и ложные таблицы от pdfplumber отбрасываются, текст больше не
  разрезается на куски;
- pdf: переносы на концах строк сохраняют дефис (`логарифмически-нормальный`,
  `во-первых`);
- pptx: управляющие символы (например, `\x0b`) заменяются пробелом;
- сборка docx: управляющие символы вычищаются перед добавлением рана;
- тесты на очистку таблиц и управляющие символы.

### Changed

- версия пакета повышена до `0.8.1.dev0`.

## [0.8.0.dev0] - 2026-12-15

### Added

- сноски в docx: Markdown `[^1]` создаёт настоящую сноску Word
  (`word/footnotes.xml`), потеря `build.footnotes` больше не возникает;
- прямой pdf печатается через Chrome (затем Chromium, затем Edge); путь к
  браузеру можно задать переменной `DOCMUX_BROWSER`;
- pdf: текст разбирается по строкам с координатами, картинки и таблицы
  вставляются в порядке чтения (между абзацами), текст таблиц не дублируется;
- GitHub Actions CI: ubuntu + windows, Python 3.11–3.13, ruff, mypy, pytest;
- тесты сносок, позиционирования картинок и выбора браузера.

### Changed

- версия пакета повышена до `0.8.0.dev0`.

## [0.7.0.dev0] - 2026-12-15

### Added

- `create --to pdf`:
  - `--pdf-engine direct`: pandoc HTML + MathML, CSS из профиля, печать через
    Edge/Chromium headless;
  - `--pdf-engine docx`: сборка docx и экспорт через Word COM (Windows,
    PowerShell), `--keep-docx`;
- `export_pdf.py`: генерация CSS профиля, запуск браузера и Word;
- тесты прямого pdf и pdf через Word.

### Removed

- extra `[word]` с pywin32 — Word COM вызывается через PowerShell.

### Changed

- версия пакета повышена до `0.7.0.dev0`.

## [0.6.0.dev0] - 2026-12-15

### Added

- команда `edit`: правка docx без пересборки — поля, ширина картинок, границы
  таблиц, повтор шапки, замена текста (в том числе по разорванным ранам),
  шрифт стиля;
- `--dry-run`, `--in-place` с `.bak`, валидация после правки (целостность и
  профиль), атомарная запись;
- тесты `edit` и CLI.

### Changed

- версия пакета повышена до `0.6.0.dev0`.

## [0.5.1.dev0] - 2026-12-15

### Added

- команда `version`: печатает версию пакета и версии контрактов, поддерживает
  `--json`.
- тесты команды `version`.

### Changed

- версия пакета повышена до `0.5.1.dev0`.

## [0.5.0.dev0] - 2026-12-15

### Added

- скилл агента `skills/docs/`: `SKILL.md` и `references/` (команды, диалект,
  вью, ошибки и коды потерь);
- POSIX sh-скрипт `skills/install.sh` для установки скилла в каталог любого
  агента (`TARGET_DIR`, `--force`).

### Removed

- команда CLI `skill install/check` — установка скилла не входит в Python-пакет.

### Changed

- версия пакета повышена до `0.5.0.dev0`.

## [0.4.0.dev0] - 2026-12-15

### Added

- команда `inspect`: вью `structure`, `styles`, `layout`, `tables`, `media`,
  `math` для docx;
- `--select` с 1-базной адресацией, `--table`, `--max-items`, `--json`,
  человекочитаемый вывод;
- тесты всех вью и CLI.

### Changed

- версия пакета повышена до `0.4.0.dev0`.

## [0.3.0.dev0] - 2026-12-15

### Added

- команда `check`: проверка docx (целостность пакета и соответствие профилю
  `report`), Markdown (диалект и ресурсы) и хаба (манифест, файлы, хеши);
- реестр правил: `zip.integrity`, `xml.wellformed`, `rels.broken`,
  `media.missing`, `doc.empty`, `md.path.absolute`, `md.asset.missing`,
  `md.math.delimiter`, `md.table.shape`, `md.heading.skip`, `fmt.*`,
  `tbl.*`, `code.font`, `doc.toc`, `doc.pagenums`, `hub.*`;
- отчёт `docmux/check/1`, `--json`, `--only`, `--max-findings`,
  `--warnings-as-errors`, коды возврата `0/3/6`;
- тесты правил, CLI и хаба.

### Changed

- версия пакета повышена до `0.3.0.dev0`.

## [0.2.0.dev0] - 2026-12-15

### Added

- команда `create`: md → docx через pandoc AST и python-docx с профилем `report`,
  а также html, odt, rtf, epub, pptx через pandoc;
- предобработка Markdown: wikilinks, embeds, callouts, комментарии, block refs,
  подсветка, понижение уровней заголовков, типографика;
- преобразование HTML-таблиц с объединениями в pipe-таблицы (чтение и сборка);
- нумерация рисунков и таблиц, подписи, заголовки листингов, ширина картинок,
  формулы через math2docx;
- команда `deps`: проверка pandoc, браузера, Word, docling, tesseract;
- команда `profiles show` и загрузка пользовательских TOML-профилей;
- тесты сборки docx/html, предобработки, профилей и окружения.

### Changed

- версия пакета повышена до `0.2.0.dev0`.

## [0.1.0.dev0] - 2026-12-15

### Added

- каркас пакета: `pyproject.toml`, версия в `src/docmux/version.py`, экспорт `docmux.read`;
- разбор CLI для команд `read`, `check`, `edit`, `create`, `inspect`, `deps`,
  `profiles`, `skill`;
- протокол адаптера и реестр `AdapterRegistry`;
- контрактные типы `Asset`, `Loss`, `Manifest`, `Document`, `BuildResult`
  и исключения с кодами возврата;
- команда `read`: запись `md + assets + manifest.json`, идемпотентность по
  sha256, защита от перезаписи без `--force`;
- адаптеры чтения: pandoc (docx, odt, html, rtf, epub), pptx, xlsx,
  pdfplumber, docling, md;
- извлечение картинок из docx, pptx и pdf в `assets/`, дедупликация;
- OCR-фолбэк для сканированных pdf через Tesseract (`--ocr`, `--ocr-lang`);
- реестр кодов потерь, `headings.none` при отсутствии заголовков,
  `pdf.ocr` при распознавании текста;
- версии контрактов `md/1`, `manifest/1`, `cli/1`, `profile/1` в `docmux --version`;
- тесты CLI, адаптеров, ошибок и чтения.
