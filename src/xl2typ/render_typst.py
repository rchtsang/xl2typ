from dataclasses import dataclass, field, fields

from .config import Config, TableConfig, TypstValue
from .model import BorderSide, CellData


@dataclass(slots=True)
class TypstCell:
    """Typst table.cell representation of one Excel cell."""
    body: str
    args: list[str] = field(default_factory=list)

    @classmethod
    def from_data(cls, cell: CellData) -> "TypstCell":
        args = []
        if cell.span:
            rowspan, colspan = cell.span
            args.extend([
                f"rowspan: {rowspan}",
                f"colspan: {colspan}",
            ])

        if cell.fill:
            args.append(f"fill: {_typst_color(cell.fill)}")

        if stroke := _typst_border(cell.borders):
            args.append(f"stroke: {stroke}")

        return cls(_cell_body(cell), args)

    def __str__(self) -> str:
        if not self.args:
            return f"[{self.body}]"

        return f"table.cell({', '.join(self.args)})[{self.body}]"


def render_table(rows: list[list[CellData]], cfg: Config, max_column: int) -> str:
    pad = ' ' * cfg.padding
    table_args = _table_args(cfg.table, max_column)
    typst_rows = [
        f"{cfg.prefix}table(",
        *[f"  {arg}," for arg in table_args],
    ] + [
        f"  {', '.join(str(TypstCell.from_data(cell)) for cell in row)},"
        for row in rows
    ] + [
        ")"
    ]

    return "\n".join(f"{pad}{row}" for row in typst_rows)


def _typst_arg_name(name: str) -> str:
    return name.replace("_", "-")


def _typst_value(value: TypstValue) -> str:
    if isinstance(value, list):
        return f"({', '.join(value)})"
    return str(value)


def _table_args(table: TableConfig, max_column: int) -> list[str]:
    args = []
    columns = table.columns if table.columns is not None else max_column
    args.append(f"columns: {_typst_value(columns)}")

    for cfg_field in fields(table):
        if cfg_field.name == "columns":
            continue

        if (value := getattr(table, cfg_field.name)) is not None:
            args.append(f"{_typst_arg_name(cfg_field.name)}: {_typst_value(value)}")

    return args


def _typst_color(color: str) -> str:
    if color.startswith("#"):
        return f'rgb("{color}")'
    return color


def _cell_body(cell: CellData) -> str:
    if cell.runs:
        return "".join(_text_run(run.text, run.color) for run in cell.runs)
    if cell.font_color:
        return _text_run(cell.text, cell.font_color)
    return cell.text


def _text_run(text: str, color: str | None) -> str:
    if color:
        return f"#text(fill: {_typst_color(color)})[{text}]"
    return text


def _typst_border(borders: dict[str, BorderSide]) -> str | None:
    if not borders:
        return None

    sides = [
        f"{name}: {side.width} + {_typst_color(side.color)}"
        for name, side in borders.items()
    ]
    return f"({', '.join(sides)})"
