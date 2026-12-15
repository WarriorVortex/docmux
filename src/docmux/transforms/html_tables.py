from __future__ import annotations

import re
from html.parser import HTMLParser

TABLE_RE = re.compile(r"<table\b.*?</table>", re.IGNORECASE | re.DOTALL)


def _int_attr(value: str | None, default: int) -> int:
    if value is None:
        return default
    try:
        return max(int(value.strip()), 1)
    except ValueError:
        return default


class _TableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[tuple[str, int, int]]]] = []
        self._table: list[list[tuple[str, int, int]]] | None = None
        self._row: list[tuple[str, int, int]] | None = None
        self._cell: list[str] | None = None
        self._colspan = 1
        self._rowspan = 1
        self._depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        name = tag.lower()
        if name == "table":
            self._depth += 1
            if self._depth == 1:
                self._table = []
            return
        if self._depth != 1:
            return
        if name == "tr":
            self._row = []
        elif name in {"td", "th"} and self._row is not None:
            attribute = {key.lower(): value for key, value in attrs}
            self._colspan = _int_attr(attribute.get("colspan"), 1)
            self._rowspan = _int_attr(attribute.get("rowspan"), 1)
            self._cell = []
        elif name == "br" and self._cell is not None:
            self._cell.append(" ")

    def handle_endtag(self, tag: str) -> None:
        name = tag.lower()
        if name == "table":
            if self._depth == 1:
                if self._table is not None:
                    self.tables.append(self._table)
                self._table = None
            self._depth = max(self._depth - 1, 0)
            return
        if self._depth != 1:
            return
        if name in {"td", "th"} and self._cell is not None and self._row is not None:
            text = " ".join("".join(self._cell).split())
            self._row.append((text, self._colspan, self._rowspan))
            self._cell = None
        elif name == "tr" and self._row is not None and self._table is not None:
            if self._row:
                self._table.append(self._row)
            self._row = None

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell.append(data)


def _escape(value: str) -> str:
    return value.replace("|", "\\|")


def _to_markdown(table: list[list[tuple[str, int, int]]]) -> str:
    cells: dict[tuple[int, int], str] = {}
    occupied: set[tuple[int, int]] = set()
    max_cols = 0
    for row_index, row in enumerate(table):
        column = 0
        for text, colspan, rowspan in row:
            while (row_index, column) in occupied:
                column += 1
            for dr in range(rowspan):
                for dc in range(colspan):
                    key = (row_index + dr, column + dc)
                    occupied.add(key)
                    if dr == 0 and dc == 0:
                        cells[key] = text
            column += colspan
            max_cols = max(max_cols, column)
    if not occupied or max_cols == 0:
        return ""
    max_rows = max(row for row, _ in occupied) + 1
    grid = [[cells.get((row, column), "") for column in range(max_cols)] for row in range(max_rows)]
    lines = [
        "| " + " | ".join(_escape(cell) for cell in grid[0]) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    lines.extend("| " + " | ".join(_escape(cell) for cell in row) + " |" for row in grid[1:])
    return "\n".join(lines)


def convert_html_tables(text: str) -> str:
    def replace(match: re.Match[str]) -> str:
        parser = _TableParser()
        parser.feed(match.group(0))
        parser.close()
        rendered = [table for table in (_to_markdown(item) for item in parser.tables) if table]
        if not rendered:
            return match.group(0)
        return "\n\n" + "\n\n".join(rendered) + "\n\n"

    return TABLE_RE.sub(replace, text)
