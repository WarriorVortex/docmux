# Вью `inspect`

| Вью | Ключи результата |
|---|---|
| `structure` | `paragraphs`, `tables`, `blocks[]` с `kind`, `index`, `style`, `outline_level`, `text` или `rows`/`columns` |
| `styles` | `defaults`, `used[]` (`style`, `paragraphs`), `fonts[]` (`font`, `size_pt`, `bold`, `italic`, `source`, `runs`) |
| `layout` | `sections[]`: `page_width_cm`, `page_height_cm`, `orientation`, `margin_*_cm`, `header_distance_cm`, `footer_distance_cm`, `header_text`, `footer_text`, `break_type` |
| `tables` | `tables[]`: `rows`, `columns`, `style`, `widths_cm[]`, `borders_pt`, `header_repeat`, `autofit`, `cells[]` (`row`, `col`, `text`, `grid_span`, `v_merge`, `shaded`) |
| `media` | `images[]`: `file`, `media_type`, `width_cm`, `height_cm`, `anchor` (`inline`/`anchor`), `alt`, `name` |
| `math` | `count`, `equations[]`: `paragraph`, `display`, `text` |

## Примеры

```powershell
docmux inspect report.docx --view structure --json
docmux inspect report.docx --view tables --table 2 --json
docmux inspect report.docx --view tables --select tables.1.rows --json
docmux inspect report.docx --view tables --select tables.1.cells.1.text --json
docmux inspect report.docx --view media --json
```

## Правила `--select`

- Путь делится по точкам.
- Ключи словаря — имена полей, индексы списков — с 1.
- Ошибка пути → код `2` с подсказкой.

## Ограничение вывода

`--max-items N` (по умолчанию 50) обрезает все списки в результате рекурсивно.
Для больших документов передавать большее значение или использовать `--select`.
