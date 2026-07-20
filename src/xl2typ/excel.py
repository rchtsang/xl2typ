from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import cast

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

from .model import BorderSide, CellData, CellSpan, CellTextRun


def load_table(xlsx_path: Path, sheetname: str | None = None) -> Worksheet:
    """Load a worksheet from an Excel workbook."""
    wb = load_workbook(xlsx_path, rich_text=True)
    assert wb, "failed to load: {}".format(str(xlsx_path))
    ws = wb[sheetname] if sheetname else wb.active
    return cast(Worksheet, ws)


def worksheet_to_cells(
    ws: Worksheet,
    timefmt: str,
    mod: Callable[[str], str] | None = None,
) -> list[list[CellData]]:
    merged_starts, merged_cells = _merged_cells(ws)
    rows = []

    for r in range(1, ws.max_row + 1):
        row_cells = []
        for c in range(1, ws.max_column + 1):
            if (r, c) in merged_cells:
                continue

            row_cells.append(_cell_data(
                ws.cell(r, c),
                r,
                c,
                timefmt,
                span=merged_starts.get((r, c)),
                mod=mod,
            ))
        rows.append(row_cells)

    return rows


def _merged_cells(ws: Worksheet) -> tuple[dict[tuple[int, int], CellSpan], set[tuple[int, int]]]:
    merged_starts = {}
    merged_cells = set()

    for merged_range in ws.merged_cells.ranges:
        ul_col, ul_row, lr_col, lr_row = range_boundaries(str(merged_range))
        ul_col = cast(int, ul_col)
        ul_row = cast(int, ul_row)
        lr_col = cast(int, lr_col)
        lr_row = cast(int, lr_row)
        start_cell = (ul_row, ul_col)

        merged_starts[start_cell] = (
            lr_row - ul_row + 1,
            lr_col - ul_col + 1,
        )

        for cell in merged_range.cells:
            if cell != start_cell:
                merged_cells.add(cell)

    return merged_starts, merged_cells


def _cell_data(
    cell: Cell,
    row: int,
    col: int,
    timefmt: str,
    span: CellSpan | None = None,
    mod: Callable[[str], str] | None = None,
) -> CellData:
    text, runs = _cell_text(cell, timefmt)
    if mod:
        text = mod(text)
        runs = []

    rowspan, colspan = span if span else (1, 1)
    return CellData(
        text=text,
        row=row,
        col=col,
        rowspan=rowspan,
        colspan=colspan,
        fill=_fill(cell),
        font_color=_font_color(cell),
        runs=runs,
        borders=_border(cell),
    )


def _cell_text(cell: Cell, timefmt: str) -> tuple[str, list[CellTextRun]]:
    value = cell.value
    if isinstance(value, CellRichText):
        base_color = _font_color(cell)
        runs = [
            CellTextRun(text, color)
            for text, color in (_rich_text_part(part, base_color) for part in value)
            if text
        ]
        return "".join(run.text for run in runs), runs

    return _plain_text(value, timefmt), []


def _rich_text_part(part: str | TextBlock, base_color: str | None) -> tuple[str, str | None]:
    if isinstance(part, TextBlock):
        return part.text, _color(part.font.color)
    return str(part), base_color


def _plain_text(value, timefmt: str) -> str:
    if isinstance(value, datetime):
        return value.strftime(timefmt)
    if value is not None:
        return str(value)
    return ""


def _color(color) -> str | None:
    if color is None:
        return None

    if color.type == "rgb" and color.rgb:
        return f"#{color.rgb[-6:].lower()}"

    return None


def _fill(cell: Cell) -> str | None:
    if cell.fill.fill_type != "solid":
        return None

    return _color(cell.fill.fgColor)


def _font_color(cell: Cell) -> str | None:
    return _color(cell.font.color)


def _border_width(style: str | None) -> str | None:
    if style is None:
        return None

    widths = {
        "hair": "0.25pt",
        "thin": "0.5pt",
        "medium": "1pt",
        "thick": "1.5pt",
        "double": "1pt",
    }
    return widths.get(style, "0.5pt")


def _border_side(side) -> BorderSide | None:
    if side is None:
        return None

    if width := _border_width(side.style):
        return BorderSide(width, _color(side.color) or "black")

    return None


def _border(cell: Cell) -> dict[str, BorderSide]:
    borders = {}
    for name in ("left", "right", "top", "bottom"):
        if side := _border_side(getattr(cell.border, name)):
            borders[name] = side
    return borders
