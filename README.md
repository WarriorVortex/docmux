# docmux

Превращает документы в читаемый Markdown с ресурсами и собирает из Markdown
docx, html, odt, rtf, epub, pptx и pdf.

Статус: ветка `feat/read` — реализованы команды `read`, `create` (docx, html,
odt, rtf, epub, pptx; pdf — пока нет), `check`, `inspect`, `deps` и
`profiles show`. Команды `edit` и `skill` пока завершаются сообщением
`not implemented yet`.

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
  api.py          read, create, check, deps
  checks.py       правила проверки docx, Markdown и хаба
  views.py        вью inspect для docx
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

Опции: `[pdf-layout]` — docling, `[ocr]` — pytesseract, `[word]` — pywin32.

## Использование

```powershell
docmux --version
docmux read lecture.pdf -o src/lecture
```
