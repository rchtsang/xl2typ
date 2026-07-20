from dataclasses import dataclass, field

from .config import Config
from .model import BorderSide, CellData


@dataclass(slots=True)
class HtmlCell:
    """Typst html.elem representation of one HTML table cell."""
    body: str
    attrs: dict[str, str] = field(default_factory=dict)

    @classmethod
    def from_data(cls, cell: CellData, inline_styles: bool = True) -> "HtmlCell":
        attrs = {}
        if cell.rowspan > 1:
            attrs["rowspan"] = str(cell.rowspan)
        if cell.colspan > 1:
            attrs["colspan"] = str(cell.colspan)

        if inline_styles and (style := _css_style(cell)):
            attrs["style"] = style

        return cls(_cell_body(cell), attrs)

    def __str__(self) -> str:
        attrs = f", attrs: {_html_attrs(self.attrs)}" if self.attrs else ""
        return f'#html.elem("td"{attrs})[{self.body}]'


def render_html_table(rows: list[list[CellData]], cfg: Config) -> str:
    pad = ' ' * cfg.padding
    table_attrs = _table_attrs(cfg)
    attrs = f", attrs: {_html_attrs(table_attrs)}" if table_attrs else ""
    lines = [f'{cfg.prefix}html.elem("table"{attrs})[']

    for row in rows:
        lines.append('  #html.elem("tr")[')
        for cell in row:
            html_cell = HtmlCell.from_data(cell, cfg.html.inline_styles)
            lines.append(f"    {html_cell}")
        lines.append("  ]")

    lines.append("]")
    return "\n".join(f"{pad}{line}" for line in lines)


def _table_attrs(cfg: Config) -> dict[str, str]:
    attrs = {}
    if cfg.html.table_class:
        attrs["class"] = cfg.html.table_class
    if cfg.html.table_id:
        attrs["id"] = cfg.html.table_id
    if cfg.html.table_style:
        attrs["style"] = cfg.html.table_style
    return attrs


def _html_attrs(attrs: dict[str, str]) -> str:
    items = [f"{key}: {_typst_string(value)}" for key, value in attrs.items()]
    return f"({', '.join(items)})"


def _typst_string(value: str) -> str:
    escaped = value.replace("\\", "\\\\").replace('"', '\\"')
    escaped = escaped.replace("\n", "\\n")
    return f'"{escaped}"'


def _css_style(cell: CellData) -> str | None:
    styles = []
    if cell.fill:
        styles.append(f"background-color: {cell.fill}")
    if cell.font_color and not cell.runs:
        styles.append(f"color: {cell.font_color}")

    for name, side in cell.borders.items():
        styles.append(f"border-{name}: {_css_border(side)}")

    if not styles:
        return None

    return "; ".join(styles) + ";"


def _css_border(side: BorderSide) -> str:
    return f"{side.width} solid {side.color}"


def _cell_body(cell: CellData) -> str:
    if cell.runs:
        return "".join(_text_run(run.text, run.color) for run in cell.runs)
    return cell.text


def _text_run(text: str, color: str | None) -> str:
    if color:
        attrs = _html_attrs({"style": f"color: {color};"})
        return f'#html.elem("span", attrs: {attrs})[{text}]'
    return text
