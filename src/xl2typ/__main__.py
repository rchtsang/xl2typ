import argparse
from pathlib import Path

from . import Config, convert, load_table


def run() -> None:
    cfg = Config()

    parser = argparse.ArgumentParser("xl2typ", description=__doc__)
    parser.add_argument('xlsx_path', type=Path,
        help="path to xlsx workbook")
    parser.add_argument('sheetname', nargs='?', type=str, default=None,
        help="sheetname of table (defaults to active sheet)")
    parser.add_argument('-o', '--output', type=Path, default=None,
        help="path to output file (default replace .xlsx with .typ)")
    parser.add_argument('--prefix', type=str, default=cfg.prefix,
        help=f"prefix the typst output (default: {cfg.prefix})")
    parser.add_argument('--padding', type=int, default=cfg.padding,
        help=f"space padding (default: {cfg.padding})")
    parser.add_argument('--output-format', choices=("table", "html"),
        default=cfg.output,
        help=f"Typst output format (default: {cfg.output})")
    parser.add_argument('--columns', default=cfg.table.columns,
        help="Typst table columns argument (default: integer max columns)")
    parser.add_argument('--rows', default=cfg.table.rows,
        help="Typst table rows argument")
    parser.add_argument('--gutter', default=cfg.table.gutter,
        help="Typst table gutter argument")
    parser.add_argument('--column-gutter', dest='column_gutter',
        default=cfg.table.column_gutter,
        help="Typst table column-gutter argument")
    parser.add_argument('--row-gutter', dest='row_gutter',
        default=cfg.table.row_gutter,
        help="Typst table row-gutter argument")
    parser.add_argument('--inset', default=cfg.table.inset,
        help="Typst table inset argument")
    parser.add_argument('--align', default=cfg.table.align,
        help="Typst table align argument")
    parser.add_argument('--fill', default=cfg.table.fill,
        help="Typst table fill argument")
    parser.add_argument('--stroke', default=cfg.table.stroke,
        help="Typst table stroke argument")
    parser.add_argument('--html-table-class', default=cfg.html.table_class,
        help=f"HTML table class attribute (default: {cfg.html.table_class})")
    parser.add_argument('--html-table-id', default=cfg.html.table_id,
        help="HTML table id attribute")
    parser.add_argument('--html-table-style', default=cfg.html.table_style,
        help="HTML table style attribute")
    parser.add_argument('--no-inline-styles', action='store_false',
        dest='inline_styles', default=cfg.html.inline_styles,
        help="do not emit Excel fills and borders as inline CSS")

    args = parser.parse_args()

    if not args.xlsx_path.exists():
        parser.error(f"file not found: {args.xlsx_path}")

    cfg.prefix = args.prefix
    cfg.padding = args.padding
    cfg.output = args.output_format
    cfg.table.columns = args.columns
    cfg.table.rows = args.rows
    cfg.table.gutter = args.gutter
    cfg.table.column_gutter = args.column_gutter
    cfg.table.row_gutter = args.row_gutter
    cfg.table.inset = args.inset
    cfg.table.align = args.align
    cfg.table.fill = args.fill
    cfg.table.stroke = args.stroke
    cfg.html.table_class = args.html_table_class
    cfg.html.table_id = args.html_table_id
    cfg.html.table_style = args.html_table_style
    cfg.html.inline_styles = args.inline_styles

    ws = load_table(args.xlsx_path, sheetname=args.sheetname)

    if args.output is None:
        args.output = args.xlsx_path.with_suffix(".typ")

    with open(args.output, 'w', encoding="utf-8") as f:
        f.write(convert(ws, cfg))


if __name__ == "__main__":
    run()
