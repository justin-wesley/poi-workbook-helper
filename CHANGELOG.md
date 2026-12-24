# Changelog

Notable changes to poi-workbook-helper. Each pull request adds its entry under `[Unreleased]`; the
release workflow renames that section to the released version and uses it as the GitHub release
notes, so links need their whole `https://` address. After the first release, each GitHub release also lists its pull requests by label.

Sections, when they have entries: **Upgrade notes** (anything that can break or change an existing
build or workbook, with what to do about it), **Added**, **Changed**, **Fixed**, **Build and docs**. A version can
start with **Highlights**, one to four short bullets that each begin with a bold title.

## [Unreleased]

## [1.0.0] - 2026-12-24

The first release: Excel workbooks with fluent builders, or from records and annotated classes, on top of Apache POI. It
needs Java 17, and the module for Kotlin needs Kotlin 2.2 or newer. The
[README](https://github.com/wesleyhome-com/poi-workbook-helper/blob/main/README.md) has quick starts for all of this.

### Highlights

- **Reports from records and data classes.** One call turns a list of them into a titled Excel table, with a format for each type of value.
- **Totals and calculated columns.** Tables and reports can have totals rows, and columns that Excel calculates.
- **Streaming for very large files.** With `EXCEL_STREAM`, rows and records are read while the file is written, so the memory does not grow with their number.
- **A Kotlin DSL.** Nested blocks describe sheets, rows, tables and reports, in a module of its own.

### Added

#### Sheets and cells

- Builders for workbooks, sheets, rows and cells that follow each other, so that there are no indexes to count. Cells can also be reached
  by address, such as `cell("B2")`.
- Values of all common types. Dates and times look like dates without a format, and links are written with `Link`.
- Formulas. One that cannot be read is reported with the formula, the cell and the sheet when the workbook is created.
- Merged cells, column widths, `autosize()`, hidden columns, and frozen rows and columns.
- Rules for what a user can enter: lists, numbers, dates, text lengths and formulas, with `withValidation`.
- Print setup: paper size, scale, margins, print area, repeated rows and columns, gridlines, header and footer, with `withPrintSetup`.
- Colored stripes for ranges that are not tables, with `withBanding`.

#### Styles

- Named styles that build on each other and can be combined, and styling of single cells on top of them. Cells that look the same share one
  POI style.
- Fonts, borders, alignment, wrapping, and colors as one of the `IndexedColors` or any `RgbColor`.
- Formats for dates, whole numbers, decimals, currency, accounting, fractions, powers of ten and ZIP codes, and any other with
  `withNumberFormat("0.00 \"kg\"")`.

#### Tables

- Excel tables with the built-in styles, from `startTable()` to `endTable(...)`.
- Names for tables, and formulas that refer to them, such as `SUM(Sales[Amount])` and `[@Price]*[@Quantity]`.
- Totals rows with labels, functions and formulas, such as `TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM)`.

#### Reports

- `ReportGenerator.createReport(orders, Order.class)` writes a titled table from records, Kotlin data classes or annotated classes. Records and
  data classes need no annotations.
- `@Report` and `@ReportColumn` set the title, description, colors, headers, column order, formats, formatters, links and totals.
- `@CalculatedColumn` adds a column that Excel calculates.
- Several reports in one workbook, also next to other sheets and rows, with `ReportGenerator.into(workbook)`.

#### Files and very large workbooks

- `.xlsx` files, streamed `.xlsx` files, and `.xls` files, which have no tables and no reports.
- `writeTo(path)` creates, saves and closes the workbook, and replaces a file only by a complete one. `createWorkbook()` returns the POI
  `Workbook` for everything else.
- `streamRows` and `createStreamedReport` read their items while the workbook is written and keep none of them. In an
  `EXCEL_STREAM` workbook, the memory then does not grow with the number of rows, except for links and merged cells. Tables, totals rows and calculated columns work there as well.
- Much of what Excel would not open is refused with an exception that says what is wrong and where, such as tables with duplicate headers, overlapping
  tables, and texts or formulas that are too long.

#### Kotlin

- A DSL in a module of its own, `poi-workbook-helper-kotlin`: `workbook { sheet("Sales") { row { cell(42) { bold() } } } }`. It covers
  styles, tables, formulas, printing, reports and streamed rows.

### Build and docs

- Apache POI 6.0.1 is the only dependency of the Java library.
- Runnable [examples](https://github.com/wesleyhome-com/poi-workbook-helper/tree/main/examples/src/main).
- The [API documentation](https://wesleyhome-com.github.io/poi-workbook-helper/api/) of both modules.

[Unreleased]: https://github.com/wesleyhome-com/poi-workbook-helper/compare/v1.0.0...HEAD
[1.0.0]: https://github.com/wesleyhome-com/poi-workbook-helper/releases/tag/v1.0.0
