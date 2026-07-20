# xl2typ

a simple package to convert an excel spreadsheet to Typst table source.

## Usage

```sh
xl2typ workbook.xlsx --inset 5pt --stroke none --align center
```

Supported Typst table flags: `--columns`, `--rows`, `--gutter`,
`--column-gutter`, `--row-gutter`, `--inset`, `--align`, `--fill`, and
`--stroke`. Values are passed through as Typst snippets.

To generate Typst source that emits real HTML table elements:

```sh
xl2typ workbook.xlsx --output-format html --html-table-class report-table
typst compile --features html workbook.typ workbook.html
```

HTML output uses `#html.elem` and maps Excel fills and borders to inline CSS by
default. Use `--no-inline-styles` to only emit structure and attributes.

## Tests

```sh
python -m unittest discover -s tests
```
