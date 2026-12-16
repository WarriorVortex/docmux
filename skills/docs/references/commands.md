# Команды docmux

## `read`

```
docmux read SOURCE [-o DIR] [--assets NAME] [--adapter NAME]
  [--quality standard|high] [--pages RANGE] [--slides RANGE] [--sheets LIST]
  [--images all|hybrid|none] [--no-images] [--track-changes accept|all|reject]
  [--encoding auto|utf-8|cp1251]
  [--ocr auto|on|off] [--ocr-lang LANGS] [--vault DIR]
  [--timeout SEC] [--max-pages N] [--max-rows N] [--force]
```

- Вход: docx, odt, html/htm, rtf, epub, pptx, xlsx, pdf, md.
- Выход: `<stem>.md`, `assets/`, `manifest.json`.
- Для PDF, PPTX и XLSX дополнительно пишется `locators.json` (`docmux/locators/1`):
  1-базные диапазоны строк для страниц, слайдов и листов; Markdown не меняется.
- По умолчанию `-o` — `<каталог входа>/<stem>/`.
- `--images hybrid` (по умолчанию) — извлекает контентные картинки, включая
  страницы без текста; пропускает только повторяющийся полноформатный фон
  (`images.background`).
- `--images all` — извлекает все image-объекты, включая фоны и полноформатные
  сканы; `--images none` (или `--no-images`) — без извлечения, потеря
  `images.disabled` с числом картинок.
- Режим входит в `manifest.adapter.options.images` и учитывается при проверке
  совместимости выходного каталога.
- `--quality high` для pdf включает docling (extra `[pdf-layout]`).
- `--ocr auto` включает Tesseract для страниц без текста, если движок доступен;
  Tesseract ищется в `PATH` и типовых местах установки, путь можно задать
  переменной `DOCMUX_TESSERACT`; языки — `--ocr-lang` (по умолчанию `rus+eng`).
  По умолчанию используется `--psm 6` (единый блок текста, меньше ложных
  пробелов внутри слов); переопределение — `DOCMUX_OCR_PSM` (например, `3`
  для страниц с колонками).

## `create`

```
docmux create SOURCE.md [-o OUT] [--to docx|html|odt|rtf|epub|pptx|pdf]
  [--profile NAME|PATH] [--dialect auto|gfm|obsidian|authoring]
  [--typography] [--asset-path DIR]... [--metadata K=V]...
  [--pdf-engine direct|docx] [--keep-docx] [--no-validate] [--force]
```

- Формат берётся из `-o` или `--to`; по умолчанию `docx`.
- `pdf`: `--pdf-engine direct` (по умолчанию) — pandoc HTML + браузер
  (Chrome, затем Chromium, затем Edge; переопределение `DOCMUX_BROWSER`),
  `--pdf-engine docx` — сборка docx и экспорт через Word COM (Windows,
  PowerShell); `--keep-docx` сохраняет промежуточный docx рядом с pdf.
- CSS для прямого pdf строится из профиля (`--profile`).
- `--profile` применяется к docx и pdf; для остальных форматов выдаётся
  предупреждение.
- Профиль по умолчанию — `report`.

## `edit`

```
docmux edit SOURCE (-o OUT | --in-place)
  [--margins L/T/R/B] [--image-width N=WIDTH]...
  [--table-borders N=P|all=P]... [--repeat-header N=on|off]...
  [--replace OLD=>NEW]... [--font STYLE=FAMILY,SIZE[,bold][,italic]]...
  [--dry-run] [--no-backup] [--no-validate] [--profile NAME|PATH]
  [--json] [--quiet]
```

- Меняет только указанные узлы, остальное сохраняет.
- Порядок применения: шрифты → поля → таблицы → картинки → текст.
- `--margins`: `left/top/right/bottom` в см.
- `--image-width`: `N=12cm` или `N=300px` (индекс с 1).
- `--table-borders`: `2=0.5pt` или `all=0.5pt`.
- `--repeat-header`: `1=on` или `1=off`.
- `--replace`: `OLD=>NEW`; ищет в пределах абзаца, в том числе по разорванным ранам.
- `--font`: `"Heading 1=Times New Roman,16,bold"` (флаги `bold`, `italic`).
- `--dry-run` печатает план и ничего не пишет.
- `--in-place` создаёт `SOURCE.bak`, если не указан `--no-backup`.
- После правки выполняется проверка целостности (и формата, если задан профиль);
  при ошибке файл не записывается.

## `check`

```
docmux check TARGET [--only LEVELS] [--profile NAME|PATH]
  [--max-findings N] [--warnings-as-errors] [--json] [--quiet]
```

- `TARGET`: `.docx`, `.md` или каталог-хаб.
- `LEVELS`: `integrity`, `dialect`, `format` (через запятую или несколько `--only`).
- `--profile` включает проверку формата docx.
- Коды: `0` — чисто, `3` — предупреждения, `6` — ошибки.

## `inspect`

```
docmux inspect FILE --view structure|styles|layout|tables|media|math
  [--select PATH] [--table N] [--max-items N] [--json] [--quiet]
```

- `--select` — путь по ключам и 1-базным индексам: `tables.1.cells.1.text`.
- `--table N` — только для `--view tables`.
- `--max-items` — предел длины списков в выводе (по умолчанию 50).

## `version`

```
docmux version [--json]
```

Печатает версию пакета и версии контрактов (`md/1`, `manifest/1`, `cli/1`,
`profile/1`). `--json` — конверт `cli/1` с полем `result.version` и
`result.contracts`.

## `deps`

```
docmux deps [--json]
```

Проверяет pandoc, браузер, Word, docling, tesseract. Код `4`, если нет
обязательного инструмента (pandoc). Tesseract ищется в `PATH` и типовых
местах установки (Windows: `Program Files`, `LocalAppData`), переопределение —
`DOCMUX_TESSERACT`.

## `profiles`

```
docmux profiles show NAME [--json]
```

`NAME` — встроенный профиль `report` или путь к TOML-файлу.

## Общие флаги

`--json` (конверт `cli/1`), `--quiet`, `--verbose`, `--force` (где применимо).
`--json` и `--quiet` взаимоисключающие.
