from __future__ import annotations

from datetime import date, datetime, time
from importlib.metadata import version as package_version
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from docmux.adapters.base import ReadOptions
from docmux.errors import CorruptDocument, DocmuxError
from docmux.locators import compose_segments
from docmux.losses import make_loss
from docmux.model import Document, Loss, Manifest


def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return " ".join(str(value).split()).replace("|", "\\|")


def _table_markdown(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    padded = [row + [""] * (width - len(row)) for row in rows]
    lines = ["| " + " | ".join(padded[0]) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    lines.extend("| " + " | ".join(row) + " |" for row in padded[1:])
    return "\n".join(lines)


class XlsxAdapter:
    name = "xlsx"
    formats = frozenset({"xlsx"})
    quality = 0

    def __init__(self) -> None:
        self.version = package_version("openpyxl")

    def can_read(self, path: Path) -> bool:
        return True

    def read(self, path: Path, options: ReadOptions) -> Document:
        try:
            values_wb = load_workbook(str(path), data_only=True)
            formulas_wb = load_workbook(str(path), data_only=False)
        except Exception as exc:
            raise CorruptDocument(f"cannot open xlsx: {exc}") from None

        warnings: list[str] = []
        losses: list[Loss] = []
        try:
            names = values_wb.sheetnames
            requested = list(options.sheets) if options.sheets else names
            selected = []
            for name in requested:
                if name in names:
                    selected.append(name)
                else:
                    warnings.append(f"sheet not found: {name}")
            if not selected:
                raise DocmuxError("no sheets selected", hint="check the --sheets list")

            merged_total = 0
            formulas_total = 0
            segments: list[tuple[str, int, str | None, str]] = []
            sheet_indices = {sheet_name: idx for idx, sheet_name in enumerate(names, start=1)}
            for name in selected:
                values_ws = values_wb[name]
                formulas_ws = formulas_wb[name]

                merged_total += len(list(values_ws.merged_cells.ranges))
                for row in formulas_ws.iter_rows():
                    for cell in row:
                        if cell.data_type == "f":
                            formulas_total += 1

                rows: list[list[str]] = []
                truncated = False
                for row_index, row in enumerate(values_ws.iter_rows(values_only=True), start=1):
                    if row_index > options.max_rows:
                        if any(value is not None for value in row):
                            truncated = True
                        continue
                    if all(value is None for value in row):
                        continue
                    rows.append([_cell_text(value) for value in row])
                if truncated:
                    warnings.append(f"sheet '{name}' is truncated at {options.max_rows} rows")
                sheet_parts = [f"## {name}"]
                table = _table_markdown(rows)
                if table:
                    sheet_parts.append(table)
                segments.append(("sheet", sheet_indices[name], name, "\n\n".join(sheet_parts)))
            md, locators = compose_segments(segments)
        finally:
            values_wb.close()
            formulas_wb.close()

        if merged_total:
            losses.append(
                make_loss(
                    "tables.merged",
                    count=merged_total,
                    message="merged cells are flattened to the top-left value",
                )
            )
        if formulas_total:
            losses.append(
                make_loss(
                    "xlsx.formulas",
                    count=formulas_total,
                    message="formulas are stored as their cached values",
                )
            )

        coverage = {
            "pages": None,
            "pages_with_text": None,
            "slides": None,
            "sheets": len(names),
            "sheets_read": len(selected),
        }
        manifest = Manifest(
            source={},
            adapter={"name": self.name, "version": self.version, "quality": self.quality},
            output={},
            coverage=coverage,
            stats={},
            losses=losses,
            warnings=warnings,
        )
        return Document(md=md, assets=[], manifest=manifest, path=path, locators=locators)
