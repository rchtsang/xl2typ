from dataclasses import dataclass, field
from typing import Literal, TypeAlias


TypstValue: TypeAlias = int | str | list[str]
OutputFormat: TypeAlias = Literal["table", "html"]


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
class HtmlConfig:
    """Typst html.elem output arguments."""
    table_class: str | None = "xl2typ"
    table_id: str | None = None
    table_style: str | None = None
    inline_styles: bool = True


@dataclass(slots=True)
class Config:
    """Default configurations for conversion."""
    padding: int = 0
    timefmt: str = "%m/%d"
    prefix: str = "#"
    output: OutputFormat = "table"
    table: TableConfig = field(default_factory=TableConfig)
    html: HtmlConfig = field(default_factory=HtmlConfig)
