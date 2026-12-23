# Changelog

Notable changes to poi-workbook-helper. Each pull request adds its entry under `[Unreleased]`; the
release workflow renames that section to the released version and uses it as the GitHub release
notes. Pull requests are also listed by label in each GitHub release.

Sections, when they have entries: **Upgrade notes** (anything that can break or change an existing
build or workbook, with what to do about it), **Added**, **Changed**, **Fixed**, **Build and docs**.

## [Unreleased]

### Upgrade notes

The [migration guide](https://github.com/wesleyhome-com/poi-workbook-helper/blob/main/MIGRATION.md)
covers these with examples, for code written for 1.6.

- **Needs Java 17 and Apache POI 6.0.1** (#1). Remove `ooxml-schemas` from your build.
- **`columnIdentifier` is the column a report writes to** (#2). It used to set only the order. A gap
  becomes blank table columns, and a report that starts at "B" leaves A free.
- **`withFormula` without arguments takes the formula as it is** (#2). Write `A1*10%` where 1.6 needed
  `A1*10%%`, which now ends up in the workbook.
- **Styling set on a cell takes effect** (#2). `withBackgroundColor`, `withAllBorders`, `isBold` and the
  like were ignored unless the cell was then saved with `as`.
- **Format methods add to a cell's named style instead of replacing it** (#2), as do `withWrappedText`
  and `withNoBackgroundColor`.
- **Named styles belong to one workbook** (#2). They were shared by all workbooks of the program. Those that a report
  defines belong to that report.
- **`as(name)` saves exactly that name** (#2), without the name of the style that the cell or styler had before.
- **Styling after `as` or `usingStyle` changes the same styler.** It returned another one, so two styles that started from one
  variable were independent, and a change in a statement of its own was lost. Start each style with `usingStyle` (#7).
- **`cellStyler()` returns a new styler every time**, so nothing carries over from one `generateStyles` to the next. Keep
  it in a variable to define a style in several steps (#7).
- **`null` as a color needs a type**, because colors can also be an `RgbColor`: `withFontColor((IndexedColors) null)` (#8).
- **`reset()` and `mergeWith` change the styler** that they are called on, like all styling. They returned another one (#7).
- **A style name that does not exist throws**, in `createWorkbook()` for a cell and right away on `CellStyler` (#7).
- **Styling a cell returns the cell** and not a `CellStyler`, so that a value or `nextCell()` can follow (#7).
- **`isBold()` is `withBoldFont()`, and `withNumericStyle()` is `withNumericFormat()`** on cells (#7).
- **`TableConfiguration`, `DefaultTableConfiguration` and `TotalsRowFunction` moved** to `com.wesleyhome.poi.api`, and
  `Hyperlink` is the record `Link` there. `DefaultTableConfiguration` is a record without a builder (#7).
- **`CellStyler` lost `getCellStyle()`, `name()`, `immutable()` and `DEFAULT_STYLE`**, and `ExtendedCellStyle` is gone (#7).
- **Functions in a `DefaultTableConfiguration` add a totals row** below the table. They had no effect. `getTotals()`
  replaces `getTotalRowFunctions()` of `TableConfiguration` (#8).
- **Font sizes that Excel does not open throw**, which are those below 1 and above 409 (#7).
- **`withSheetName` renames the sheet**, so that `sheet(name)` finds it by the new name only (#7).
- **Tables that Excel refuses throw** (#2): headers that are blank, not text or the same ignoring case,
  merged cells inside a table, and overlapping tables. So do tables that are started twice, never ended or
  ended without a start.
- **Streamed workbooks have tables** (#22). `EXCEL_STREAM` left them out. Now the files have their colors, stripes and filter
  buttons, and tables that Excel refuses throw. Remove `startTable()` and `endTable(...)` for plain cells.
- **Most formulas that Excel cannot read throw in streamed workbooks, too** (#22), such as `SUM(1,2`. `EXCEL_STREAM` wrote them, and Excel
  did not open the file. Formulas with `LET`, `LAMBDA` or a name that the workbook does not have yet are still written there.
- **Exceptions of getters and formatters in reports are wrapped** (#24), by one whose message names the property and the record. The
  original one is its cause, without an `InvocationTargetException` in between. It is an `IllegalArgumentException` or
  `NullPointerException` if the original one is, and an `IllegalStateException` for all others. Look at `getCause()` where you catch your own exceptions.
- **Values under merged cells throw.** Nobody saw them, but formulas still used them. Remove the value, or merge fewer cells.
  Cells without a value can stay, for example for a border (#19).
- **A value whose `toString()` goes to a sheet, row or cell of its own workbook throws** in `createWorkbook()`, because nothing can
  change the workbook while it is being created (#21).
- **Formulas that are too long for Excel throw** (#9), because it does not open such a workbook. In `.xlsx` files the limit is
  8,192 characters, with references to tables in the long form of the file. In `.xls` files it is 8,202 bytes, where a
  reference such as `A2` takes 5.
- **Reports with duplicate headers or identifiers throw** (#2), as do those without a column.
- **Values in `urlFormattingText` are escaped** (#2), except at its start or as `${raw:property}`.
- **Report formatters are applied** (#2), and also receive null. `formatter` had no effect before.
- **`TEXT` columns of reports write text and `FORMULA` columns write formulas** (#2). Both wrote the value
  as it was.
- **Report columns without an identifier follow the declaration order** (#2), inherited ones first.
- **Two names for `sheet(...)` that Excel would make the same throw** (#2), also if they differ only in case or in an invisible
  character, or are "Straße" and "Strasse". They used to share a sheet, or failed later.
  Reports with such names share a sheet, below each other.
- **`ReportGenerator.createReport(rows, Order.class).createWorkbook()`** replaces `new DefaultReportGenerator()`, and
  report configurations override getters such as `getReportTitle` rather than `initializeReportTitle` (#7).
- **A report without a description has no row for it.** It repeated the sheet name (#7).
- **`TotalsRowFunction` constants lost their prefix**: `SUM`, not `F_SUM` (#7).
- **`LocalTime`, `ZonedDateTime`, `OffsetDateTime` and `Calendar` are written as times and dates** that Excel can calculate with,
  by `havingValue` and reports (#15). They were text. Pass `value.toString()` to keep the text, which is also needed where
  such a value is a table header.

### Added

- `streamRows(orders, (row, order) -> ...)` on sheets, for very large ones: the rows are generated while the workbook is written, and
  none of them is kept. With `EXCEL_STREAM`, the memory does not grow with the number of rows. `streamRowsFrom` takes a function that opens a
  `Stream`, which is closed afterwards (#21).
- Tables in streamed workbooks: with `EXCEL_STREAM`, files have the same tables, totals rows, calculated columns and reports as with
  `EXCEL_OPEN`, and formulas can refer to tables (#22).
- Tables around streamed rows: `startTable()`, then `streamRows(...)`, then `endTable(...)`. The table ends at the last item, with its totals row
  below, and the rows are still never all in memory. In Kotlin, `table` blocks have `streamRows` and `streamRowsFrom` (#23).
- Reports for very many records: `ReportGenerator.createStreamedReport(orders, Order.class)` and `applyStreamedReport(...)` read the records
  while the workbook is written, and keep none of them. `createStreamedReportFrom` and `applyStreamedReportFrom` take a function that
  opens a `Stream`. In Kotlin, `streamedReport` and `streamedReportFrom` (#24).
- `ReportGenerator.into(workbook)` writes reports into a workbook that has other sheets and rows as well (#14).
- Reports on Kotlin data classes, which work like records (#14).
- Frozen rows and columns: `withFrozenRows(1)` and `withFrozenColumns(1)` on sheets, and `@Report(freezeHeader = true)` (#12).
- Rules for what a user can enter: `withValidation("B2:B100", Validation.list("Open", "Closed"))`, also for numbers, dates, text
  lengths and formulas (#12).
- Print setup: `withPrintSetup(PrintSetup.landscape().fitToWidth())`, with paper size, scale, margins, print area, repeated rows
  and columns, gridlines, header and footer (#12).
- Number formats of your own: `withNumberFormat("#,##0.00 \"kg\"")` on cells and `CellStyler`, and `numberFormat` on
  `@ReportColumn` and `@CalculatedColumn` (#12).
- Names for tables, such as `new DefaultTableConfiguration(style).withName("Sales")`, and formulas that refer to tables, such as
  `SUM(Sales[Amount])` anywhere and `[@Price]*[@Quantity]` inside the table. `@Report(tableName = "Orders")` does it for a
  report (#8).
- `@CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@[UNIT PRICE]]")` on a record or class adds a column that
  Excel calculates to its report, with a number format and a total (#9).
- Banding of ranges that are not tables, such as `withBanding("A1:D20", Banding.rows(color).skippingHeaderRows(1))` (#8).
- Totals rows of tables, with labels, functions and formulas for columns by header or position, such as
  `endTable(style, TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM))` (#8).
- Totals rows of reports: `totalFunction` of `@ReportColumn` had no effect before, and `totalsLabel` of `@Report` sets the
  text. A report configuration of your own can have one as well (#8).
- RGB colors for backgrounds, texts and borders, such as `withBackgroundColor(RgbColor.of("#1F4E79"))`. An `.xls` file
  gets the nearest of its 56 colors (#8).
- `writeTo(path)` and `writeTo(stream)` on workbooks, sheets, rows, cells and report generators, which create, save and
  close the workbook.
  A file that is already there is only replaced by a complete one (#7).
- `endTable(tableStyle)`, `autosize()` for all columns of a sheet, and `autosize(0, 2)` for several (#7).
- `notItalic()` and `notUnderlined()`, next to `notBold()`, and `withoutOwnStyling()` on cells (#7).
- `usingStyles("first", "second")` on `CellStyler`, as on cells (#7).
- Font size, italic, underline and the fraction, scientific and ZIP code formats on cells (#7).
- The names of the built-in styles as constants of `BuiltInStyles` (#7).
- Javadoc for the public types and methods (#7).
- `withFractionFormat()` and `withScientificFormat()` on `CellStyler`, and the built-in styles
  `FRACTION` and `SCI_NOTATION` (#2).
- A Kotlin DSL in a module of its own, `poi-workbook-helper-kotlin`: `workbook { sheet("Sales") { row { cell(42) { bold() } } } }`.
  It covers styles, tables, formulas, printing and reports, and needs Kotlin 2.2 or newer (#16).
- Cells up to column XFD by name, such as `cell("AAA1")`, and `CellNameHelper.parse` (#2).
- Report columns from record components, from getters that are not public, and from any other method
  without parameters (#2).
- `${raw:property}` in `urlFormattingText` for a value that must not be escaped (#2).
- `autosize()` in streamed workbooks, which used to throw (#2).
- `ReportGenerator.createReport` and `applyReport` take a report class, without a configuration.
  `createReport` takes a configuration as well (#7).
- Reports on records without annotations: every component is a column (#8).
- `applyReport` refuses texts that are too long, formulas that cannot be read and more records than fit on a
  sheet, and names the property and the record. Names in formulas, and formulas with a `[`, are checked only when the workbook is created, and so
  are the texts and formulas of a report that overrides `applyStyleAndValueToCell` (#7).
- `applyReport` refuses a title or description whose style does not exist (#7).

### Changed

- Dates look like dates without a call to `withDateFormat()`: `1/15/26`, or `1/15/26 13:45` with a time. They showed as numbers
  such as `46037`. Any number format in a style of the cell still wins (#15).
- A `java.sql.Time` shows as `13:45`, and is no longer on a day in 1970 (#15).
- A `Date` or `Calendar` that is changed after `havingValue`, or for the next record of a report, does not change cells that already
  have it (#15).
- A formula that POI cannot read fails with an `IllegalArgumentException` that names the formula, cell and sheet (#8). With
  `EXCEL_STREAM`, formulas that only Excel can read are still written (#22).
- Autosized columns with formulas have room for at least 1,234,567.89, because only Excel knows the results. They showed `###` (#8).
- `autosize` is much faster, because POI only measures the widest cells of a column: a workbook of 10,000 rows and 20 columns
  takes about a third of the time. The widths are the same but for rounding, at most 2/256 of a character. Texts with
  emoji, combining characters, or scripts such as Arabic take as long as before (#8).
- `withSheetName` replaces characters that Excel does not allow, as `sheet(name)` does (#7).
- Autosized columns are 10% and two characters wider than POI measures, which was too narrow for Excel
  (#1).
- `havingValue` can replace a value with one of another type, and removes a formula (#2).
- `CURRENCY`, `ACCOUNTING`, `FRACTION` and `SCI_NOTATION` columns of reports are formatted, and `Long`
  and other whole numbers are shown without decimals (#2).
- The ZIP code format shows five digits as `12345` rather than `00001-2345` (#2).
- Dates before 1900, which Excel does not have, are written as text such as `1850-01-01` (#2). So are those after 9999, such as
  `LocalDate.MAX`, which showed as `####` (#15).
- Links beyond the 65,530 that Excel allows on a sheet are written as text (#2).
- Spaces in link addresses become `%20` rather than `+` (#2).
- A formula may start with an equals sign (#2).
- Tables are numbered in the order they were added (#2).
- An empty title or description of a report writes no row (#2).
- Default headers of report columns are split into words: `HOME URL` rather than `HOME U R L` for `homeURL`, and
  `MAX VALUE` for `MAX_VALUE` (#7).

### Fixed

- Texts such as `_x0041_` show in `.xlsx` files as they were given, in cells, links, reports, formulas, headers and names of tables, and
  names of sheets. Excel showed `A`, because the file format takes them for the code of a character. The
  [migration guide](https://github.com/wesleyhome-com/poi-workbook-helper/blob/main/MIGRATION.md) says what to do if you wrote
  such codes on purpose. Control characters keep their code in cells, too, where `?` was written (#13).
- Formulas in `.xls` files can refer to sheets that are added later. They showed `#REF!` (#11).
- Many formulas with array constants, such as `SUM({1,2,3})`, show their results in `.xls` files. They showed `#N/A` or a
  wrong number, such as 7 instead of 21 for `SUM(A9*{1,2})`. This is for formulas with only `IF`, `AND`, `OR`, `SUM`,
  `SUMPRODUCT`, `SUMIF`, `PRODUCT`, `MIN`, `MAX`, `AVERAGE`, `COUNT`, `COUNTA`, `COUNTIF`, `LARGE`, `SMALL`, `MATCH`,
  `INDEX`, `LOOKUP`, `VLOOKUP`, `HLOOKUP` and operators, and not for every use of them. All others stay as they were and can
  still show `#N/A` or a wrong number, such as `GCD({4,6})` or `SUM(ROUND({1.26,2.35},1))`. `.xlsx` files are not affected.
  POI's formula evaluator throws `IllegalStateException: Bad skip distance` where an `IF` of an `.xls` file skips an array,
  also in files that Excel saved. One such cell makes `evaluateAll()` fail (#11).
- In `.xls` files, an array constant throws if it has more than 256 columns, or if the same formula combines ranges, as in
  `SUM((A1,B2),{1,2})`. Excel usually showed `#N/A` or a wrong number, or could not open the file (#11).
- Workbooks can be garbage collected. The library kept a reference to every workbook it had styled (#2).
- Cells, rows and sheets start and end tables where they are, not at the workbook's current cell (#2).
- `nextCell()`, `startTable()` and `autosize()` work after `cell("B2")` on a new row. They threw a
  `NullPointerException` (#2).
- Later styles in `usingStyles` keep the bold, italic and wrapping of earlier ones (#2).
- A style with nothing but an underline is underlined (#2).
- Merged cells keep their border when a cell inside them is touched (#2).
- A workbook without sheets gets an empty one, because Excel cannot open it otherwise (#2).
- A report can go back to a sheet that an earlier report used, and starts below what is there (#2).
- Null in a `URL` column of a report leaves the cell blank (#2). It threw a `NullPointerException`.

### Build and docs

- No dependencies other than Apache POI. Guava, commons-lang3, commons-text and Lombok are gone (#7).
- Built with Gradle, tested with JUnit, JaCoCo and PIT, and with runnable examples (#1, #2).
- Snapshots of `main` are published to Maven Central (#3).
- The main branch is called `main`, no longer `master` (#8).
- Pull requests only run the mutation tests for the classes that they change. All of them run after each merge (#10).
- Javadoc, a changelog and a migration guide (#7).
- The Javadoc jar of `poi-workbook-helper-kotlin` has the documentation of its API. It was empty (#18).
- `./gradlew apiSite` writes a site with the API of both modules (#18).
- Each final release puts that site at <https://wesleyhome-com.github.io/poi-workbook-helper/> (#20).

## Earlier versions

See the repository's [tags](https://github.com/wesleyhome-com/poi-workbook-helper/tags), up to
`poi-workbook-helper-1.6.4`.

[Unreleased]: https://github.com/wesleyhome-com/poi-workbook-helper/compare/poi-workbook-helper-1.6.4...HEAD
