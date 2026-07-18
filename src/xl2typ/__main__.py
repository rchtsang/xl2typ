from . import *

import argparse

cfg = Config()

parser = argparse.ArgumentParser("xl2typ", description=__doc__)
parser.add_argument('xlsx_path', type=Path,
    help="path to xlsx workbook")
parser.add_argument('-o', '--output', type=Path, default=None,
    help="path to output file (default replace .xlsx with .typ)")
parser.add_argument('--padding', type=int, default=cfg.padding,
    help=f"space padding (default: {cfg.padding}")
parser.add_argument('--columns', type=list, default=cfg.columns,
    help="typst columns argument (default: integer max columns)")

args = parser.parse_args()

assert args.xlsx_path.exists(), \
    "file not found: {}".format(str(args.xlsx_path))

cfg.padding = args.padding
cfg.columns = args.columns

ws = load_table(args.xlsx_path)

if args.output is None:
    args.output = args.xlsx_path.with_suffix(".typ")

with open(args.output, 'w') as f:
    f.write(convert(ws, cfg))
