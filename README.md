# docmux

Превращает документы в читаемый Markdown с ресурсами и собирает из Markdown
docx, html, odt, rtf, epub, pptx и pdf.

Статус: ветка `chore/infrastructure` — каркас пакета, разбор CLI, протокол
адаптеров и команда `read`. Остальные команды пока завершаются сообщением
`not implemented yet`.

## Структура

```
src/docmux/
  cli.py          разбор командной строки
  exit_codes.py   коды возврата
  errors.py       исключения
  model.py        контрактные типы
  adapters/       протокол адаптера и реестр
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

## Использование

```powershell
docmux --version
docmux read lecture.pdf -o src/lecture
docmux check report.docx --profile report
docmux edit in.docx -o out.docx --margins 2.5/2.0/1.0/2.0
docmux create report.md -o report.docx --profile report
```
