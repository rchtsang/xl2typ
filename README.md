# xl2typ

a simple package to convert an excel spreadsheet to a typst table.

## Usage

```sh
xl2typ workbook.xlsx --inset 5pt --stroke none --align center
```

Supported Typst table flags: `--columns`, `--rows`, `--gutter`,
`--column-gutter`, `--row-gutter`, `--inset`, `--align`, `--fill`, and
`--stroke`. Values are passed through as Typst snippets.

