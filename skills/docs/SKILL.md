---
name: docs
description: Всегда использовать CLI docmux для чтения, сборки, изменения и проверки документов (docx, pptx, xlsx, pdf, md).
---

# Документы через docmux

## Когда применять

- прочитать документ любого поддерживаемого формата и получить читаемый Markdown;
- собрать docx, html, odt, rtf, epub или pptx из Markdown;
- проверить документ, Markdown-файл или папку-хаб;
- разобрать структуру docx через вью `inspect`;
- проверить окружение перед работой.

## Обязательное использование docmux

- чтение любого документа → только `docmux read`;
- сборка документа → только `docmux create`;
- изменение документа → только `docmux edit` (точечно для docx) либо правка
  Markdown и `docmux create`;
- проверка и разбор → `docmux check` и `docmux inspect`.

Даже если задача кажется простой, не использовать для чтения, сборки и
изменения документов `python-docx`, `python-pptx`, `openpyxl`, `pdfplumber`,
`pandoc` или одноразовые Python-скрипты напрямую — только CLI `docmux`.

## Правила

1. Использовать только команды `docmux` для чтения, сборки, изменения и проверки
   документов. Не писать одноразовые Python-скрипты и не вызывать библиотеки
   напрямую для docx, pptx, xlsx и pdf.
2. В новом окружении сначала выполнить `docmux --version` и `docmux deps --json`.
3. Источник правок — Markdown. Точечные правки готового docx — командой
   `edit`; она меняет только указанные узлы и не пересобирает документ.
4. Всегда смотреть `losses` и `warnings` в выводе и в `manifest.json`.
5. Коды возврата:

   | Код | Значение |
   |---|---|
   | `0` | успех |
   | `2` | неверные аргументы или неподдерживаемый формат |
   | `3` | успех с предупреждениями (проверь, что потеряно) |
   | `4` | нет зависимости или профиля |
   | `5` | повреждённый или нечитаемый вход |
   | `6` | проверка не прошла |

6. `--json` — для машинного разбора, без него — человекочитаемый вывод.
   `--quiet` подавляет вывод, `--verbose` добавляет детали.
7. Существующий результат без `--force` не перезаписывается.
8. `read` не сохраняет стили исходника — это нормально. `headings.none` означает,
   что в документе не было заголовков `Heading 1..N`.

## Типовые сценарии

### Прочитать документ

```powershell
docmux read lecture.pdf -o src/lecture
docmux read report.docx -o src/report
docmux read lecture.pdf -o src/lecture --quality high
```

Результат: `<stem>.md`, `assets/`, `manifest.json`. Повторный запуск без
изменений возвращает `up_to_date: true` и ничего не перезаписывает.

Сканированный pdf без текстового слоя требует OCR: нужны extra `[ocr]` и
установленный Tesseract (ищется в `PATH` и типовых местах установки, путь
можно задать `DOCMUX_TESSERACT`). Флаги: `--ocr auto|on|off`, `--ocr-lang rus+eng`.
OCR использует `--psm 6` (единый блок текста); для колонок можно задать
`DOCMUX_OCR_PSM=3`.

### Собрать документ

```powershell
docmux create report.md -o report.docx --profile report
docmux create report.md --to html -o report.html
docmux create report.md -o report.pdf
docmux create report.md -o report.pdf --pdf-engine docx --keep-docx
```

Профиль `report`: A4, поля 2.5/1.0/2.0/2.0 см, Times New Roman 12,
подписи курсивом, таблицы без заливки, формулы `$...$` → OMML.
Прямой pdf требует Chrome (предпочтительно), Chromium или Edge; pdf через docx —
Microsoft Word и Windows.

### Поправить docx без пересборки

```powershell
docmux edit in.docx -o out.docx --margins 2.5/2.0/1.0/2.0 --dry-run
docmux edit in.docx -o out.docx --replace "старое=>новое" --table-borders all=0.5pt
docmux edit in.docx --in-place --repeat-header 1=on
```

Сначала смотреть план через `--dry-run`. При `--in-place` создаётся `.bak`.

### Проверить

```powershell
docmux check report.docx --profile report
docmux check report.md
docmux check src/lecture
```

### Разобрать docx

```powershell
docmux inspect report.docx --view structure --json
docmux inspect report.docx --view tables --table 2 --json
docmux inspect report.docx --view tables --select tables.1.rows --json
```

### Окружение

```powershell
docmux deps --json
docmux profiles show report --json
```

## Дополнительно

- `references/commands.md` — команды и флаги;
- `references/dialect.md` — правила Markdown;
- `references/views.md` — вью `inspect`;
- `references/troubleshooting.md` — коды ошибок и потерь.
