import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Border, Font, PatternFill, Side

from xl2typ import Config, convert, load_table


class ConversionRegressionTests(unittest.TestCase):
    def test_table_output_exports_fill_border_font_color_and_merge(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Header"
        ws["A1"].fill = PatternFill(fill_type="solid", fgColor="FFFF0000")
        ws["A1"].font = Font(color="FF0000FF")
        ws["A1"].border = Border(bottom=Side(style="thick", color="FF00FF00"))
        ws["B1"] = "Plain"
        ws["A2"] = "Merged"
        ws.merge_cells("A2:B2")
        ws["A2"].fill = PatternFill(fill_type="solid", fgColor="FF0000FF")
        ws["A2"].border = Border(
            left=Side(style="thin"),
            right=Side(style="medium", color="FFFF00FF"),
        )

        output = convert(_reload(wb))

        self.assertIn('columns: 2,', output)
        self.assertIn(
            'table.cell(fill: rgb("#ff0000"), '
            'stroke: (bottom: 1.5pt + rgb("#00ff00")))'
            '[#text(fill: rgb("#0000ff"))[Header]]',
            output,
        )
        self.assertIn('[Plain]', output)
        self.assertIn(
            'table.cell(rowspan: 1, colspan: 2, fill: rgb("#0000ff"), '
            'stroke: (left: 0.5pt + black, right: 1pt + rgb("#ff00ff")))'
            '[Merged]',
            output,
        )

    def test_html_output_exports_attrs_inline_styles_and_merge(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Header"
        ws["A1"].fill = PatternFill(fill_type="solid", fgColor="FFFF0000")
        ws["A1"].font = Font(color="FF0000FF")
        ws["A1"].border = Border(bottom=Side(style="thin", color="FF00FF00"))
        ws["B1"] = "Merged"
        ws.merge_cells("B1:C1")

        cfg = Config(output="html")
        cfg.html.table_class = "report-table"
        cfg.html.table_id = "excel-table"
        output = convert(_reload(wb), cfg)

        self.assertIn(
            '#html.elem("table", attrs: (class: "report-table", id: "excel-table"))[',
            output,
        )
        self.assertIn(
            '#html.elem("td", attrs: (style: '
            '"background-color: #ff0000; color: #0000ff; '
            'border-bottom: 0.5pt solid #00ff00;"))[Header]',
            output,
        )
        self.assertIn('#html.elem("td", attrs: (colspan: "2"))[Merged]', output)

    def test_rich_text_font_colors_are_preserved(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = CellRichText(
            "plain ",
            TextBlock(InlineFont(color="FFFF0000"), "red"),
            " tail",
        )
        ws["B1"] = "whole green"
        ws["B1"].font = Font(color="FF008000")

        loaded_ws = _reload(wb)
        table_output = convert(loaded_ws)

        html_cfg = Config(output="html")
        html_output = convert(loaded_ws, html_cfg)

        self.assertIn('[plain #text(fill: rgb("#ff0000"))[red] tail]', table_output)
        self.assertIn('[#text(fill: rgb("#008000"))[whole green]]', table_output)
        self.assertIn(
            '#html.elem("td")[plain '
            '#html.elem("span", attrs: (style: "color: #ff0000;"))[red] tail]',
            html_output,
        )
        self.assertIn(
            '#html.elem("td", attrs: (style: "color: #008000;"))[whole green]',
            html_output,
        )

    def test_mod_callback_uses_flattened_text_and_disables_runs(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = CellRichText(
            "plain ",
            TextBlock(InlineFont(color="FFFF0000"), "red"),
        )

        output = convert(_reload(wb), mod=str.upper)

        self.assertIn('[PLAIN RED]', output)
        self.assertNotIn('#text(fill:', output)


def _reload(wb: Workbook):
    with tempfile.TemporaryDirectory() as tmpdir:
        path = Path(tmpdir) / "workbook.xlsx"
        wb.save(path)
        return load_table(path)


if __name__ == "__main__":
    unittest.main()
