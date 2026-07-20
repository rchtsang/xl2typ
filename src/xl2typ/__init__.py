from collections.abc import Callable

from openpyxl.worksheet.worksheet import Worksheet

from .config import Config, HtmlConfig, OutputFormat, TableConfig
from .excel import load_table, worksheet_to_cells
from .model import BorderSide, CellData, CellTextRun
from .render_html import HtmlCell, render_html_table
from .render_typst import TypstCell, render_table

__all__ = [
    "BorderSide",
    "CellData",
    "CellTextRun",
    "Config",
    "HtmlCell",
    "HtmlConfig",
    "OutputFormat",
    "TableConfig",
    "TypstCell",
    "convert",
    "load_table",
]


def convert(
    ws: Worksheet,
    cfg: Config | None = None,
    mod: Callable[[str], str] | None = None,
) -> str:
    """Convert an Excel worksheet to Typst source."""
    if cfg is None:
        cfg = Config()

    rows = worksheet_to_cells(ws, cfg.timefmt, mod=mod)
    if cfg.output == "table":
        return render_table(rows, cfg, ws.max_column)
    if cfg.output == "html":
        return render_html_table(rows, cfg)

    raise ValueError(f"unsupported output format: {cfg.output}")
