# xlsx.blood

Read and write `.xlsx` (Office Open XML SpreadsheetML) files in pure
[Blood](https://blood-lang.org/), the pre-alpha systems language from
Anomaly (the OpenCode team). Built on 2026-12-30 against **Blood 0.0.28**
(the latest release at the time), using only the first-party `pkg/zip`
and `pkg/xml` packages — no FFI in the library itself. Blood is early
pre-alpha with no backward compatibility, so expect this code to need
changes as the language moves.

## Usage

```
xlsx xlsx2csv FILE.xlsx [SHEET]     sheet (default: first) as CSV to stdout
xlsx csv2xlsx IN.csv OUT.xlsx [--sheet NAME] [--freeze-top] [--widths 20,10,15]
xlsx info FILE.xlsx                sheets, dimensions, cell-type counts
xlsx --help | --version
```

```sh
printf 'name,qty,when,ok\n"apel, merah",42,2026-12-30,TRUE\n' > in.csv
xlsx csv2xlsx in.csv out.xlsx --sheet Data --freeze-top --widths 18,12,20,10
xlsx info out.xlsx
# out.xlsx: 1 sheet(s)
#   Data: 2 row(s) x 4 col(s), A1:D2 [text 4, number 1, bool 1, date 1, error 0, formula 0] freeze A2
xlsx xlsx2csv out.xlsx
# name,qty,when,ok
# "apel, merah",42,2026-12-30,TRUE
```

`csv2xlsx` infers cell types from the CSV text: empty stays empty,
`TRUE`/`FALSE` (any case) become booleans, strict numbers become numbers
(leading-zero integers like `007` stay text), ISO dates
`YYYY-MM-DD[ HH:MM[:SS]]` become date cells, and everything else is
text. CSV parsing handles quoted fields, `""` escapes and CRLF.

As a library (`lib.blood`, namespace `xlsx`): `read_workbook(bytes) ->
Workbook`, `write_workbook(Workbook) -> Vec<u8>`, plus `Sheet`/`Cell`
constructors (`cell_text`, `cell_number`, `cell_bool`, `cell_date`,
`cell_error`), `sheet_to_csv`, `parse_csv`/`infer_cell`, and Excel
serial-date conversion (`iso_to_serial`, `serial_to_iso`).

## What is implemented

- **Reading**: workbook sheet list via `xl/workbook.xml` +
  relationships (including absolute and `../` targets), shared strings
  (including rich-text runs), inline strings, numbers, booleans, error
  cells, empty/sparse cells, column widths and freeze panes. Dates are
  recognised from the cell style's number format — built-in date format
  ids plus custom format codes (quoted literals and `[bracketed]`
  sections are stripped before the heuristic runs) — and converted from
  Excel serials, including the fictitious 1900-02-29 (serial 60 maps to
  1900-02-28) and the 1904 date system. Formulas keep their formula text
  and cached value.
- **Writing**: new multi-sheet workbooks with deduplicated shared
  strings, text / number / boolean / date / datetime / error / formula
  cells, column widths, freeze panes (row, column, or both), sheet-name
  sanitising (invalid characters replaced, 31-character limit), and
  `xml:space="preserve"` for strings with leading/trailing whitespace.
  Output is a deterministic ZIP via `pkg/zip`.

## Verification

Cross-checked against Python **openpyxl 3.1.2** on 2026-12-30, both
directions:

- openpyxl read a file written by `csv2xlsx --sheet Data --freeze-top
  --widths 18,12,20,10,10` and saw exactly: sheet `Data`, dimensions
  `A1:E3`, freeze `A2`, column A width 18.0, and cell values
  `("apel, merah", 42, datetime(2026,12,30), True, "007")` and
  `('say "hi"', 3.5, datetime(2025,1,1,13,30), False, None)` with the
  right Python types.
- This tool read a two-sheet file written by openpyxl (shared strings,
  dates, datetimes, booleans, a formula, freeze pane, column width,
  UTF-8 text) and produced the matching CSV for both sheets. openpyxl
  writes formulas without a cached value, so that cell read as empty
  with `formula 1` in `info`; after patching a cached `<v>9.5</v>` into
  the sheet XML (as Excel would store it), the same file read back as
  `total,9.5`.

`blood check` and `blood test` (7 tests: serial-date round-trips
including the 1900 leap-year bug, column letters/refs, multi-sheet
write→read of every cell type, CSV parse/infer/emit, date-format
detection, inline strings/errors/sparse cells, garbage input) pass on
Blood 0.0.28.

## Limits, honestly

- Formulas are **never evaluated** — reading returns the cached value
  stored in the file (empty if the writer stored none), and writing a
  formula cell stores the cached value you supply.
- Styling is minimal: only the two date/datetime number formats are
  written, and other styles (fonts, fills, borders, alignment, number
  formats like currency/percent) are neither read nor preserved. There
  is no round-trip editing of an existing file — reading then writing
  keeps values, widths and freeze panes, not the original styling.
- No images, charts, merged cells, conditional formatting, data
  validation, filters, pivot tables, comments/notes, hyperlinks,
  defined names, print settings, or password-protected/encrypted
  workbooks.
- Date detection is a heuristic over number-format codes; an exotic
  custom format can be misclassified, and a date-formatted cell always
  displays as ISO `YYYY-MM-DD[ HH:MM:SS]` in CSV output regardless of
  its original format. Times without a date read as 1899-12-31 plus the
  time (serial < 1).
- Sheet visibility (hidden/veryHidden) is ignored; hidden sheets are
  listed and readable like visible ones. Very large sheets are held in
  memory whole (bounded by `pkg/zip`'s default limits: 256 MiB archive,
  64 MiB per part).

## Build

```sh
blood check
blood test
blood build -o ./xlsx
```

## License

MIT
