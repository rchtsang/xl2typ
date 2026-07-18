from dataclasses import dataclass, fields, field
from typing import cast, Callable, TypeAlias
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet

"""
convert xlsx sheet to typst table
"""

TypstValue: TypeAlias = int | str | list[str]

@dataclass(slots=True)
class TableConfig:
    """Typst table function arguments."""
    columns: TypstValue | None = None
    rows: TypstValue | None = None
    gutter: TypstValue | None = None
    column_gutter: TypstValue | None = None
    row_gutter: TypstValue | None = None
    inset: TypstValue | None = None
    align: TypstValue | None = None
    fill: TypstValue | None = None
    stroke: TypstValue | None = None

@dataclass(slots=True)
class Config():
    """default configurations for conversion"""
    padding: int = 0
    timefmt: str = "%m/%d"
    prefix: str = "#"
    table: TableConfig = field(default_factory=TableConfig)

def _typst_arg_name(name: str) -> str:
    return name.replace("_", "-")

def _typst_value(value: TypstValue) -> str:
    if isinstance(value, list):
        return f"({', '.join(value)})"
    return str(value)

def _color_to_typst(color) -> str | None:
    if color is None:
        return None

    if color.type == "rgb" and color.rgb:
        rgb = color.rgb[-6:]
        return f'rgb("#{rgb.lower()}")'

    return None

def _fill_to_typst(cell: Cell) -> str | None:
    fill = cell.fill
    if fill.fill_type != "solid":
        return None

    return _color_to_typst(fill.fgColor)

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

def _side_to_typst(side) -> str | None:
    if side is None:
        return None

    width = _border_width(side.style)
    if width is None:
        return None

    color = _color_to_typst(side.color) or "black"
    return f"{width} + {color}"

def _border_to_typst(cell: Cell) -> str | None:
    sides = []
    for name in ("left", "right", "top", "bottom"):
        stroke = _side_to_typst(getattr(cell.border, name))
        if stroke:
            sides.append(f"{name}: {stroke}")

    if not sides:
        return None

    return f"({', '.join(sides)})"

def _table_args(table: TableConfig, max_column: int) -> list[str]:
    args = []
    columns = table.columns if table.columns is not None else max_column
    args.append(f"columns: {_typst_value(columns)}")

    for cfg_field in fields(table):
        if cfg_field.name == "columns":
            continue

        value = getattr(table, cfg_field.name)
        if value is not None:
            args.append(f"{_typst_arg_name(cfg_field.name)}: {_typst_value(value)}")

    return args

def _cell_to_typst(text: str, args: list[str]) -> str:
    if not args:
        return f"[{text}]"

    return f"table.cell({', '.join(args)})[{text}]"

def load_table(xlsx_path: Path, sheetname: str | None = None) -> Worksheet:
    """load a worksheet from an excel workbook"""
    wb = load_workbook(xlsx_path)
    assert wb, "failed to load: {}".format(str(xlsx_path))
    ws = wb[sheetname] if sheetname else wb.active
    return cast(Worksheet, ws)

def convert(
    ws: Worksheet,
    cfg: Config | None = None,
    mod: Callable[[str], str]|None = None,
) -> str:
    """convert an excel worksheet to a typst table"""
    if cfg is None:
        cfg = Config()

    merged_starts = {}
    merged_cells = set()

    # find merged cells
    for merged_range in ws.merged_cells.ranges:
        ul_col, ul_row, lr_col, lr_row = range_boundaries(str(merged_range))
        ul_col = cast(int, ul_col)
        ul_row = cast(int, ul_row)
        lr_col = cast(int, lr_col)
        lr_row = cast(int, lr_row)
        rowspan = lr_row - ul_row + 1
        colspan = lr_col - ul_col + 1
        start_cell = (ul_row, ul_col)

        merged_starts[start_cell] = (rowspan, colspan)

        for cell in merged_range.cells:
            if cell == start_cell: continue
            merged_cells.add(cell)

    typst_rows = []

    # convert each cell to typst cell content
    for r in range(1, ws.max_row + 1):
        row_cells = []
        for c in range(1, ws.max_column + 1):
            if (r, c) in merged_cells:
                continue

            cell = ws.cell(r, c)
            value = cell.value
            if isinstance(value, datetime):
                text = value.strftime(cfg.timefmt)
            elif value is not None:
                text = str(value)
            else:
                text = ""

            if mod:
                text = mod(text)

            cell_args = []

            if (r, c) in merged_starts:
                rowspan, colspan = merged_starts[(r, c)]
                cell_args.extend([
                    f"rowspan: {rowspan}",
                    f"colspan: {colspan}",
                ])

            fill = _fill_to_typst(cell)
            if fill:
                cell_args.append(f"fill: {fill}")

            stroke = _border_to_typst(cell)
            if stroke:
                cell_args.append(f"stroke: {stroke}")

            row_cells.append(_cell_to_typst(text, cell_args))
        typst_rows.append(", ".join(row_cells))

    pad = ' ' * cfg.padding
    table_args = _table_args(cfg.table, ws.max_column)

    typst_rows = [
        f"{cfg.prefix}table(",
        *[f"  {arg}," for arg in table_args],
    ] + [
        f"  {row}," for row in typst_rows
    ] + [
        ")"
    ]

    typst_rows = [f"{pad}{row}" for row in typst_rows]

    return "\n".join(typst_rows)
