from dataclasses import dataclass
from typing import cast, Callable
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

"""
convert xlsx sheet to typst table
"""

@dataclass
class Config():
    """default configurations for conversion"""
    padding: int = 0
    columns: list[str]|None = None
    timefmt: str = "%m/%d"
    prefix: str = "#"

def load_table(xlsx_path: Path, sheetname: str | None = None) -> Worksheet:
    """load a worksheet from an excel workbook"""
    wb = load_workbook(xlsx_path)
    assert wb, "failed to load: {}".format(str(xlsx_path))
    ws = wb[sheetname] if sheetname else wb.active
    return cast(Worksheet, ws)

def convert(
    ws: Worksheet,
    cfg: Config = Config(),
    mod: Callable[[str], str]|None = None,
) -> str:
    """convert an excel worksheet to a typst table"""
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

            value = ws.cell(r, c).value
            if isinstance(value, datetime):
                text = value.strftime(cfg.timefmt)
            elif value is not None:
                text = str(value)
            else:
                text = ""

            if mod:
                text = mod(text)

            if (r, c) in merged_starts:
                rowspan, colspan = merged_starts[(r, c)]
                row_cells.append(
                    f"table.cell(rowspan: {rowspan}, "
                    f"colspan: {colspan})[{text}]")
            else:
                row_cells.append(f"[{text}]")
        typst_rows.append(", ".join(row_cells))

    pad = ' ' * cfg.padding
    columns = f"({', '.join(cfg.columns)})" if cfg.columns else ws.max_column

    typst_rows = [
        f"{cfg.prefix}table(",
        f"  columns: {columns},"
    ] + [
        f"  {row}," for row in typst_rows
    ] + [
        ")"
    ]

    typst_rows = [f"{pad}{row}" for row in typst_rows]

    return "\n".join(typst_rows)

