# docmux

Превращает документы в читаемый Markdown с ресурсами и собирает из Markdown
docx, html, odt, rtf, epub, pptx и pdf.

Статус: ветка `feat/read` — реализованы команды `read`, `create` (docx, html,
odt, rtf, epub, pptx, pdf), `check`, `inspect`, `edit`, `deps`, `version` и
`profiles show`.

## Версионирование

Пакет следует Semantic Versioning: `MAJOR.MINOR.PATCH`. Пока API не стабилен,
минорная версия повышается на каждом завершённом этапе, до релиза используется
суффикс `.devN` (например, `0.1.0.dev0`). Релизу соответствует git-тег
`vX.Y.Z` и запись в `CHANGELOG.md`.

Версия пакета хранится в одном месте — `src/docmux/version.py`.

Контракты версионируются независимо и перечислены в `docmux --version`:

| Контракт | Версия | Что фиксирует |
|---|---|---|
| `md` | `md/1` | диалект Markdown |
| `manifest` | `manifest/1` | формат `manifest.json` |
| `cli` | `cli/1` | конверт `--json` |
| `profile` | `profile/1` | профиль формата `report` |

Несовместимое изменение контракта — новый номер (`md/2`), минорное изменение
пакета не меняет номер контракта.

## Структура

```
src/docmux/
  cli.py          разбор командной строки и вывод
  api.py          read, create, check, inspect_docx, deps
  checks.py       правила проверки docx, Markdown и хаба
  views.py        вью inspect для docx
  edit.py         правка docx без пересборки
  export_pdf.py   pdf через браузер или Word
  version.py      версия пакета
  contracts.py    версии контрактов
  exit_codes.py   коды возврата
  errors.py       исключения
  model.py        контрактные типы
  losses.py       реестр кодов потерь
  dispatch.py     определение формата и выбор адаптера
  deps.py         проверка окружения
  adapters/       pandoc, pptx, xlsx, pdf, docling, md
  build/          профиль, разбор AST, рендер docx
  profiles/       report.toml
  transforms/     ресурсы, статистика, OCR, Obsidian, HTML-таблицы
skills/
  docs/           SKILL.md и references для агента
  install.sh      установка скилла в каталог агента
tests/
```

## Установка для разработки

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\python.exe -m pytest
.\.venv\Scripts\python.exe -m ruff check .
.\.venv\Scripts\python.exe -m mypy
```

Опции: `[pdf-layout]` — docling, `[ocr]` — pytesseract. Прямой pdf печатается
через Chrome (затем Chromium, затем Edge; путь можно задать переменной
`DOCMUX_BROWSER`). OCR ищет Tesseract в `PATH` и типовых местах установки,
путь можно задать переменной `DOCMUX_TESSERACT`; по умолчанию используется
`--psm 6`, переопределение — `DOCMUX_OCR_PSM`. Для pdf из docx нужен
установленный Microsoft Word (Windows, через PowerShell COM).

## Скилл для агента

Скилл лежит в `skills/docs/` (`SKILL.md` и `references/`) и не привязан к
конкретному агенту. Установка — отдельный POSIX sh-скрипт; каталог скиллов
указывается явно:

```sh
# OpenCode
sh skills/install.sh "$HOME/.config/opencode/skills"

# Claude Code
sh skills/install.sh "$HOME/.claude/skills"

# любой другой агент — свой каталог скиллов
sh skills/install.sh /path/to/agent/skills

# перезаписать существующий скилл
sh skills/install.sh --force "$HOME/.config/opencode/skills"
```

Скрипт копирует `skills/docs` в `<TARGET_DIR>/docs`; без `--force` существующий
скилл не перезаписывается. На Windows запускать из Git Bash или MSYS2.
В самом `docmux` команды `skill` нет.

## Использование

```powershell
docmux --version
docmux version --json
docmux read lecture.pdf -o src/lecture
docmux create report.md -o report.docx --profile report
docmux create report.md -o report.pdf
docmux create report.md -o report.pdf --pdf-engine docx --keep-docx
```
