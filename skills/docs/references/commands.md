# Команды docmux

## `read`

```
docmux read SOURCE [-o DIR] [--assets NAME] [--adapter NAME]
  [--quality standard|high] [--pages RANGE] [--slides RANGE] [--sheets LIST]
  [--no-images] [--track-changes accept|all|reject] [--encoding auto|utf-8|cp1251]
  [--ocr auto|on|off] [--ocr-lang LANGS] [--vault DIR]
  [--timeout SEC] [--max-pages N] [--max-rows N] [--force]
```

- Вход: docx, odt, html/htm, rtf, epub, pptx, xlsx, pdf, md.
- Выход: `<stem>.md`, `assets/`, `manifest.json`.
- По умолчанию `-o` — `<каталог входа>/<stem>/`.
- `--no-images` → потери `images.skipped`.
- `--quality high` для pdf включает docling (extra `[pdf-layout]`).
- `--ocr auto` включает Tesseract для страниц без текста, если движок доступен.

## `create`

```
docmux create SOURCE.md [-o OUT] [--to docx|html|odt|rtf|epub|pptx|pdf]
  [--profile NAME|PATH] [--dialect auto|gfm|obsidian|authoring]
  [--typography] [--asset-path DIR]... [--metadata K=V]...
  [--pdf-engine direct|docx] [--keep-docx] [--no-validate] [--force]
```

- Формат берётся из `-o` или `--to`; по умолчанию `docx`.
- `pdf` пока не реализован.
- `--profile` применяется к docx; для остальных форматов выдаётся предупреждение.
- Профиль по умолчанию — `report`.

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
обязательного инструмента (pandoc).

## `profiles`

```
docmux profiles show NAME [--json]
```

`NAME` — встроенный профиль `report` или путь к TOML-файлу.

## Общие флаги

`--json` (конверт `cli/1`), `--quiet`, `--verbose`, `--force` (где применимо).
`--json` и `--quiet` взаимоисключающие.
