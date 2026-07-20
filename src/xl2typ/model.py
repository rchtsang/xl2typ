from dataclasses import dataclass, field


CellSpan = tuple[int, int]


@dataclass(slots=True)
class BorderSide:
    width: str
    color: str = "black"


@dataclass(slots=True)
class CellData:
    text: str
    row: int
    col: int
    rowspan: int = 1
    colspan: int = 1
    fill: str | None = None
    font_color: str | None = None
    borders: dict[str, BorderSide] = field(default_factory=dict)

    @property
    def span(self) -> CellSpan | None:
        if self.rowspan == 1 and self.colspan == 1:
            return None
        return self.rowspan, self.colspan
