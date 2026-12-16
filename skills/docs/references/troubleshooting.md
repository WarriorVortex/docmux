# Ошибки, потери и коды возврата

## Коды возврата

| Код | Что делать |
|---|---|
| `0` | всё хорошо |
| `2` | исправить аргументы, путь или формат |
| `3` | успех с предупреждениями: прочитать `losses` и `warnings` |
| `4` | установить недостающее: pandoc, профиль, extra |
| `5` | файл повреждён или нечитаем (например, pdf без текстового слоя) |
| `6` | проверка не прошла: смотреть `findings` |

## Частые проблемы

| Симптом | Причина и действие |
|---|---|
| `pandoc not found` | установить pandoc 3.1+ |
| `pdf has no text layer` | скан: установить `[ocr]` и Tesseract или передать `--ocr on` |
| `docling is not installed` | `pip install "docmux[pdf-layout]"` или `--quality standard` |
| `output file already exists` | осознанно добавить `--force` |
| `md or assets were modified after reading` | md правили вручную: `read --force` перезапишет или проверить `check hub` |
| `image not found` | проверить путь относительно md или `--asset-path` |
| `math.unsupported` | формула не сконвертирована и осталась текстом; проверить LaTeX |
| `headings.none` | в источнике нет Heading-стилей; это не ошибка |
| `image relationship is not defined` | битый docx; открыть в Word и пересохранить |

## Коды потерь `read`

- `headings.none` — заголовки не найдены;
- `tables.merged` — объединённые ячейки сплющены;
- `images.disabled` — извлечение изображений отключено (`--images none` или `--no-images`);
- `images.background` — в режиме `hybrid` пропущены повторяющиеся фоновые
  полноформатные изображения;
- `images.skipped` — изображения не удалось извлечь по другой причине;
- `images.external` — внешние ссылки на изображения;
- `images.svg` — SVG не встраивается в docx;
- `headers.footers`, `comments` — колонтитулы и комментарии не переносятся;
- `tracked-changes` — ревизии показаны как вставки/удаления;
- `pdf.layout`, `pdf.tables`, `pdf.ocr` — особенности pdf;
- `xlsx.formulas`, `tables.merged` — особенности xlsx;
- `pptx.grouped`, `pptx.chart`, `pptx.smartart` — особенности pptx;
- `links.wikilink`, `links.block`, `obsidian.callout`, `obsidian.comment` — предобработка Obsidian.

## Правила `check`

- `integrity`: `zip.integrity`, `xml.wellformed`, `rels.broken`, `media.missing`, `doc.empty`;
- `dialect`: `md.path.absolute`, `md.asset.missing`, `md.math.delimiter`, `md.table.shape`, `md.heading.skip`;
- `format`: `fmt.page.size`, `fmt.page.margins`, `fmt.font.body`, `fmt.font.heading`, `fmt.caption.*`, `fmt.caption.numbering`, `tbl.border`, `tbl.shading`, `tbl.header`, `code.font`, `doc.toc`, `doc.pagenums`;
- `hub`: `hub.manifest`, `hub.md`, `hub.asset`, `hub.hash`.
