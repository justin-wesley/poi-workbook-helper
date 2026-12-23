# Migrating from 1.6 to 2.0

For code that uses 1.6.4. Version 2.0 is not released yet, and more breaking changes are planned, so **this
guide is still growing**. The [changelog](CHANGELOG.md) also lists what is new.

If you read only one part, read [Output looks different](#output-looks-different): nothing fails there, but the
workbooks change.

- [Does not build or start](#does-not-build-or-start)
- [Throws now](#throws-now)
- [Output looks different](#output-looks-different)
- [Workarounds you can remove](#workarounds-you-can-remove)

## Does not build or start

### Java and dependencies

| | 1.6.4 | 2.0 |
| --- | --- | --- |
| Java | 8 | 17 |
| Apache POI | 4.0.1 | 6.0.1 |
| Excel schemas | `ooxml-schemas` 1.4 | `poi-ooxml-lite` 6.0.1 |

The group and artifact are still `com.wesleyhome.poi:poi-workbook-helper`.

- On an older Java, loading the library fails with `UnsupportedClassVersionError`.
- If your build names a POI version itself, raise it to 6.0.1. Remove `ooxml-schemas` and `poi-ooxml-schemas`, whose
  classes `poi-ooxml-lite` replaces.
- If your own code uses Excel schema classes (`org.openxmlformats…`) that `poi-ooxml-lite` does not have, add
  `poi-ooxml-full` and exclude `poi-ooxml-lite`. The two contain the same classes and do not go together.
- Code of yours that calls POI directly has to move from POI 4 to 6 as well. See
  [POI's changes](https://poi.apache.org/changes.html).
- Guava, commons-lang3 and commons-text are no longer on the compile classpath of your project. Declare them if you
  use them.

### API

Most calls compile unchanged. These do not:

- **Renamed methods of a cell:** `isBold()` is `withBoldFont()`, and `withNumericStyle()` is `withNumericFormat()`, as on
  `CellStyler`.
- **Styling a cell returns the cell**, where `withBackgroundColor`, `withFontColor`, `isBold`, `notBold`,
  `withHorizontalAlignment` and the borders returned a `CellStyler`. A chain can now go on with a value or `nextCell()`. Code
  that keeps the result in a `CellStyler` variable has to change, and so does code that calls these on it:

  | `CellStyler` in 1.6 | Cell in 2.0 |
  | --- | --- |
  | `mergeWith(styler)` | `usingStyle(name)`, or `usingStyles(name, name)` for several |
  | `reset()` | `withoutOwnStyling()`, which keeps the named styles |
  | `applyEach(values, …)` | a loop of your own |

  Look at the result when you change such a line, because 1.6 ignored styling like this one:

  ```java
  // "total" is green and bold. 1.6: the cell has no styling at all
  cell.withFontColor(IndexedColors.RED).mergeWith(workbook.cellStyler().usingStyle("total"));
  // 2.0: the cell is red and bold, because its own styling wins
  cell.withFontColor(IndexedColors.RED).usingStyle("total");
  // 2.0: the cell is green and bold
  cell.usingStyle("total");
  ```

- **`DefaultTableConfiguration.builder()` is gone.** Pass the style to `endTable`:

  ```java
  // 1.6
  cell.endTable(DefaultTableConfiguration.builder().tableStyle(TableStyle.TABLE_STYLE_MEDIUM_2).build());
  // 2.0
  cell.endTable(TableStyle.TABLE_STYLE_MEDIUM_2);
  ```

- **The totals functions of a table are written.** In 1.6, a list of functions in `DefaultTableConfiguration` had no
  effect. In 2.0 it adds a totals row below the table, so the next row is one further down, and it throws if there is
  something below the table already or if there are more functions than columns. Leave the list out for no totals row.
- **`null` as a color** is ambiguous, because colors can also be an `RgbColor`. Leave the call out if it did nothing, or
  write for example `withTopBorder(BorderStyle.THIN, (IndexedColors) null)` for a line in the default color.

- **Moved to `com.wesleyhome.poi.api`**, out of the `internal` package unless another one is named:

  | 1.6.4 | 2.0 |
  | --- | --- |
  | `TableConfiguration`, `DefaultTableConfiguration` | the same names |
  | `TotalsRowFunction`, from `com.wesleyhome.poi.api.report.annotations` | the same name |
  | `Hyperlink` with `getUrl()` and `getLinkText()` | the record `Link` with `address()` and `text()` |
  | `DefaultWorkbookGenerator.BuiltinStyles` | `BuiltInStyles`, where `alignName` is `alignment` |

- **Gone from `CellStyler`:** `getCellStyle()`, `name()`, `immutable()` and `DEFAULT_STYLE`. A style
  that was saved with `as` does not change when you go on with its styler, so there is nothing to freeze.
- **`new DefaultCellStyler()` and `new DefaultCellStyler(name)` are gone**, because styles now belong to a workbook.

  ```java
  // 1.6
  CellStyler styler = new DefaultCellStyler();
  // 2.0
  CellStyler styler = workbook.cellStyler();
  ```

- **Your own implementation of `CellStyler`, `CellGenerator` or another generator** needs the new methods as well.
- **`GeneratorHelper` and `CellNameHelper.CELL_PATTERN`** are no longer public.
- **`DefaultReportGenerator` is no longer public, and `create()` is `createWorkbook()`.**

  ```java
  // 1.6
  new DefaultReportGenerator().applyReport(orders, new AnnotatedReportConfiguration<>(Order.class)).create();
  // 2.0
  ReportGenerator.createReport(orders, Order.class).createWorkbook();
  ReportGenerator.createReport(orders, Order.class).writeTo(Path.of("orders.xlsx"));
  ReportGenerator.createNewWorkbook().applyReport(orders, configuration).createWorkbook();
  ```

- **`initializeSheetName`, `initializeReportTitle`, `initializeReportDescription` and `initializeTableConfiguration`**
  are gone from the report configurations. Override `getReportSheetName`, `getReportTitle`,
  `getReportDescriptionDetail` and `getTableConfiguration`, which are public, instead.
- **`hasReportDescriptionDetails()` is gone.** Return null from `getReportDescriptionDetail()` for a report without a
  description.
- **`TotalsRowFunction` constants have no prefix**: `F_SUM` is `SUM`. `getFunctionEnum()` is gone.
- **`getTotalRowFunctions()` of `TableConfiguration` is gone.** It had no effect. Return the totals of a table from
  `getTotals()`, such as `TableTotals.of(functions)` for a function per column.
- **`createReportTitleStyle()` of `DefaultReportStyler` is gone.** Override `createStyles` instead.
- **After `super.createStyles(styler)` of `DefaultReportStyler`, the styler holds no styling.** In 1.6 it held the
  title's, and `styler.withBackgroundColor(YELLOW).as("DATE")` had no effect. Now it replaces `DATE`. Dates
  still look like dates, but for other styles, such as `CURRENCY`, add the format.
- **`DerivedFormatter`, `SafeLazyInitializer`, `SupplierInitializer`, `AnnotatedTableConfiguration`,
  `FieldColumnConfiguration`, `MethodColumnConfiguration` and `AbstractAnnotatedColumnConfiguration`** are gone or no
  longer public. For a column of your own, implement `ColumnConfiguration`.
- **Classes in the `internal` package** changed more than this guide lists.

## Throws now

### Fluent API

Unless noted, the exception comes from `createWorkbook()` and names the sheet and the cell or range.

**Table headers must be different texts.** 1.6 wrote tables with other headers, but Excel does not open such a
file without repairing it. Blank headers, numbers, dates, formulas, and headers that differ only in case or in an invisible
character are refused, and so is a header with more than 255 characters. `LocalTime`, `ZonedDateTime`, `OffsetDateTime` and
`Calendar` count as dates now, so use their `toString()` for a header.

```java
// 1.6
cell.havingValue(2026).startTable();
// 2.0
cell.havingValue("2026").startTable();
```

**Tables cannot overlap or contain merged cells.**

**Tables of `EXCEL_STREAM` must follow these rules, too.** 1.6 left them out of the file, so it did not matter what was in them.

**Formulas of `EXCEL_STREAM` are checked.** 1.6 wrote anything, such as `SUM(1,2`, and Excel did not open the file. Most of these throw
now. Formulas that only Excel can read are still written, such as those with `LET`, `LAMBDA`, another workbook, or a name that you add to the
created workbook. Some unusual ones are refused although Excel would open them, for example `(A1):(B2)`, or more than 128 nested parentheses.

**Merged cells cannot hide a value or formula.** 1.6 wrote it to the file, where only the first of the merged cells shows, but
formulas such as `SUM(A1:C1)` still used it. Leave the value out, or merge fewer cells. If it is meant for formulas only, put
it into a column that you `hide`. Blank cells and empty texts can stay under merged cells, with their borders.

```java
// 1.6
sheet.cell("A1").havingValue("Title").mergeWithNextXCells(2);
sheet.cell("B1").havingValue(42);
// 2.0
sheet.cell("A1").havingValue("Title").mergeWithNextXCells(2);
sheet.cell("D1").havingValue(42);
```

**Tables must be started and ended in pairs**, on the same sheet and for every workbook type. Otherwise there is an
`IllegalStateException`, at the call that is out of place:

- A second `startTable()` before `endTable(...)`. 1.6 printed a message and ignored it.
- A table that is still open in `createWorkbook()`. 1.6 left it out.
- `endTable(...)` without `startTable()`. 1.6 did nothing for `EXCEL_STREAM` and `EXCEL_BIN`, and threw a
  `NullPointerException` for `EXCEL_OPEN`.

**A style name that does not exist** throws, and the message names the cell and the style. 1.6 wrote the cell without a
style. The style may still be defined after the cell that uses it. On `CellStyler`, `usingStyle` and `usingStyles` throw
right away. Look out for names that 1.6 joined, see [Styles on cells](#styles-on-cells).

**A value whose `toString()` goes to a sheet, row or cell of its own workbook**, such as `sheet("Data")` or `cell("A1")`, throws,
because nothing can change the workbook while it is being created. Get what it needs before.

**A font size below 1 or above 409** throws in `withFontSize(...)`. Excel does not open such a file.

**Two sheet names that become the same in Excel** throw in `sheet(...)`. Excel ignores case, does not allow some
characters, and takes at most 31 of them, so "a/b", "a b" and "A b" are the same. So are "Straße" and "Strasse", and names
that differ only in an invisible character. 1.6 wrote "a/b" and "a b" to one sheet,
and failed for "A b" in `createWorkbook()`. If you relied on that, use the same name for both.

### Reports

These throw in `applyReport(...)`, before anything of the report is written.

- **Two headers that are the same ignoring case**, or longer than 255 characters.
- **Two columns with the same `columnIdentifier`.** 1.6 silently dropped one of them.
- **A `columnIdentifier` outside A to XFD.**
- **A report without a displayed column.**
- **A method with parameters, or without a result, that has `@ReportColumn`.** 1.6 ignored it, or failed.
- **A `urlFormattingText` that refers to a property that is not a column**, even if there is no data.
- **A value in the host of a `urlFormattingText` that needs escaping**, such as `example.com:8080` for `https://${host}/`,
  unless it is marked as raw. See [Links](#links).
- **A text of more than 32,767 characters.** `create()` used to throw for these, without naming the property and the
  record.
- **A formula that cannot be read** in a `FORMULA` column. 1.6 wrote its text. Names, and formulas with a `[`, are only
  checked by `createWorkbook()`, because the table that they refer to may be added later.
- **A title or description style that does not exist** in the report. See [Named styles](#named-styles-belong-to-one-workbook).
- **More records than there are rows** below the header in Excel, which has 1,048,576.
- **A `totalFunction` that needs numbers on a column of texts, links, booleans or ZIP codes**, and `SUM` on dates.

A report that overrides `applyStyleAndValueToCell` may write something else than the column holds, so its texts and
formulas are only checked by `createWorkbook()`.

## Output looks different

### Percent signs in formulas

Without arguments, `withFormula` no longer goes through `String.format`. **Search your code for `%%`**: 2.0 writes it
to the workbook as it is.

```java
// 1.6
cell.withFormula("A1*10%%");
// 2.0
cell.withFormula("A1*10%");

// With arguments nothing changes.
cell.withFormula("A%d*10%%", 1);
```

### Totals rows

**`totalFunction` works.** 1.6 ignored it. Now the table has a totals row below the records, with "Total" in the first
column without a function. Remove `totalFunction` if you do not want that row, or set the text with
`@Report(totalsLabel = "Sum")`.

### Report columns

**`columnIdentifier` is now the column in the sheet.** 1.6 used it only for the order, and always started at A without
gaps. In 2.0, columns "A" and "D" leave B and C as blank table columns named `Column2` and `Column3`, and a report whose
first column is "B" starts at B, with its title. To keep the layout of 1.6, use letters without gaps, starting at A.

```java
// 1.6 writes to A and B, 2.0 to B and E
@ReportColumn(columnIdentifier = "B") String name;
@ReportColumn(columnIdentifier = "E") int score;

// 2.0, with the layout of 1.6
@ReportColumn(columnIdentifier = "A") String name;
@ReportColumn(columnIdentifier = "B") int score;
```

**Columns without an identifier have a fixed order**: after the ones with an identifier, first the fields in the
order they are declared, then the methods by property name. Inherited ones come first in each group. In 1.6 the
order had nothing to do with the declaration.

**More methods become columns.** 1.6 ignored `@ReportColumn` on methods that are not getters, such as `total()`. Remove
the annotation if you do not want the column.

### Report values

- **`formatter` works.** 1.6 never called it. It also receives null, so it has to handle that.
- **`TEXT` columns write text.** 1.6 wrote numbers as numbers and dates as serial numbers. Use another column type if
  you calculate with the values.
- **`FORMULA` columns write a formula.** 1.6 wrote its text.
- **`CURRENCY`, `ACCOUNTING`, `FRACTION` and `SCI_NOTATION` columns are formatted.** 1.6 left them plain. `CURRENCY` shows whole
  dollars, so 1234.5 becomes `$1,235`; `ACCOUNTING` shows cents.
- **`Long` and other whole numbers show no decimals**, like `Integer`: 7 rather than 7.00.
- **Default headers are split into words.** `homeURL` becomes `HOME URL` rather than `HOME U R L`, and `MAX_VALUE`
  becomes `MAX VALUE` rather than `M A X  V A L U E`. `firstName` is still `FIRST NAME`. Letters outside A to Z become
  capitals as well, so `naïveName` is `NAÏVE NAME`. Names that now give the same header, such as `_id` and
  `id`, throw. To solve that, or to keep an old header, set the `columnHeader`.
- **An empty title or description** writes no row. 1.6 wrote a blank one.
- **A report without a `description`** has no row for it, so its table starts one row higher. 1.6 repeated the sheet
  name there, unless it was the title as well. To keep the row, set the `description`.
- **An empty header** becomes `Column1`, or the number of its column in the table.

### Styles on cells

**Styling that is set on a cell works.** 1.6 ignored `withBackgroundColor`, `withFontColor`, `isBold` (now
`withBoldFont`), `notBold`, the borders and `withHorizontalAlignment`, unless you then called `as` on the cell itself.
Leftover calls that never did anything now show.

```java
CellGenerator cell = sheet.nextCell().havingValue(1);
cell.withBackgroundColor(IndexedColors.YELLOW); // 1.6: no color. 2.0: yellow
```

**Formats add to the named style.** `withDateFormat`, `withDateTimeFormat`, `withIntegerFormat`, `withNumericFormat`,
`withCurrencyFormat`, `withAccountingFormat`, `withWrappedText` and `withNoBackgroundColor` used to replace the cell's
style, and `usingStyle` replaced them. Now what is set on the cell always goes on top of its named style, in whichever
order you call them.

```java
// "total" is bold. 1.6: number format, not bold. 2.0: number format and bold
cell.usingStyle("total").withNumericFormat();
```

`withoutWrappedText()` had no effect on a cell whose named style wraps text. Now it turns the wrapping off.

**`usingStyles` combines more.** In 1.6 the last style removed bold, italic, underline and wrapping of the ones before
it unless it had them too. Now it only does so if it says so, with `notBold()`, `notItalic()`,
`notUnderlined()` or `withoutWrappedText()`.

**`as(name)` saves exactly that name.** 1.6 added the name of the style that the cell or the styler had before, so
search for style names with an underscore.

```java
styles.withBoldFont().as("total").withItalicFont().as("mine");
other.usingStyle("mine_total"); // 1.6
other.usingStyle("mine");       // 2.0
```

**`cellStyler()` returns a new styler every time**, and `generateStyles` passes a new one to its function.
In 1.6 the workbook had only one, so what was not yet saved with `as`, or came before the first `reset()`, ended up in
the next style as well. A `reset()` at the
start does no harm, but is not needed any more. Keep the styler in a variable to define a style in several steps.

```java
workbook.cellStyler().withBoldFont();
workbook.cellStyler().as("total"); // 1.6: bold. 2.0: a style without any styling

CellStyler styler = workbook.cellStyler();
styler.withBoldFont();
styler.as("total");                // bold in both
```

**A styler goes on after `as` and `usingStyle`.** In 1.6 the next change then went to another styler. Look for these two,
because both still compile. The names below are those of 2.0.

- Several styles that start from one variable now add up. Start each one with `usingStyle`:

  ```java
  CellStyler base = workbook.cellStyler().withBoldFont().as("base");
  // 1.6: "underlined" is bold and underlined. 2.0: it is italic as well
  base.withItalicFont().as("italic");
  base.withUnderline().as("underlined");
  // 2.0, with the result of 1.6
  base.usingStyle("base").withItalicFont().as("italic");
  base.usingStyle("base").withUnderline().as("underlined");
  ```

- A change in a statement of its own was lost and now counts. Remove it if you do not want it:

  ```java
  CellStyler styler = workbook.cellStyler().usingStyle("base");
  styler.withItalicFont();
  styler.as("mine"); // 1.6: bold. 2.0: bold and italic
  ```

**`mergeWith` and `reset` change the styler**, as all styling does, and return it. In 1.6 they returned another one. To
start several styles from the same one, call `usingStyle`, which returns a new styler. The result can look different, because
`mergeWith` combines more now, as `usingStyles` does: with a bold `base`, "baseRed" was red but not bold in 1.6, and is red
and bold in 2.0. Add `notBold()` before `as` to keep the look of 1.6.

```java
// 1.6
base.mergeWith(red).as("baseRed");
base.mergeWith(blue).as("baseBlue");
// 2.0, where "baseBlue" would have what only "red" says as well
base.as("base");
base.usingStyle("base").mergeWith(red).as("baseRed");
base.usingStyle("base").mergeWith(blue).as("baseBlue");
```

**Combined styles have no name.** 1.6 also saved `usingStyles(List.of("BOLD", "DATE"))` on the workbook's styler as
`"DATE_BOLD"`. In 2.0, call `as("DATE_BOLD")` on the result.

### Named styles belong to one workbook

1.6 kept named styles for the whole program, so a style defined for one workbook could be used in the next. Now every
workbook starts with only the built-in styles.

```java
void defineStyles(WorkbookGenerator workbook) {
    workbook.cellStyler().withBoldFont().as("total");
}
```

Call such a method for every workbook. In reports, the same goes for a `ReportStyler` that changes a built-in style such
as `DATE`: it affects only the reports that use the styler, not the ones after it.

The names that a `ReportStyler` defines are only known in the reports that use it. Two reports in one workbook can use the
same name for different looks, and a report cannot use a name of another one.

### Links

- Spaces in addresses become `%20`. 1.6 wrote `+`.
- In `urlFormattingText`, the values of `${this}` and `${property}` are escaped, except at the very start. This fixes
  values such as "a&b", but also changes slashes. Use `${raw:property}` for a value that is part of the address
  already: a path, a query, a host or a port.

  ```java
  // 1.6
  @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://${host}/${path}")
  // 2.0
  @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://${raw:host}/${raw:path}")
  ```

  If your values are escaped already, for example by a getter, use `raw:` as well, or they are escaped twice.

### Values, columns and tables

- **Streamed workbooks have tables.** 1.6 ignored `startTable()` and `endTable(...)` for `EXCEL_STREAM`. Now the file has the
  table, with its colors, stripes and filter buttons. Remove both calls for plain cells.
- **`havingValue` follows the new value.** After `havingValue(true)`, `havingValue("true")` writes text, where 1.6 wrote
  a boolean. After `havingValue("x")` or a formula, a number is written as a number, where 1.6 wrote text or a formula.
- **Dates without a number format** look like dates. 1.6 showed `46037` for January 15, 2026. If you want that number, use
  `withNumberFormat("General")`.
- **`LocalTime`, `ZonedDateTime`, `OffsetDateTime` and `Calendar`** are written as times and dates. 1.6 wrote their
  `toString()`. Excel knows no time zones, so the cell has the time of the value's own zone, and the zone is lost. Call
  `havingValue(value.toString())` to keep it. An `Instant` and an `OffsetTime` are still text: Excel has a date for
  `instant.atZone(zone)`, and a time for `offsetTime.toLocalTime()`.
- **Dates before 1900 and after 9999** are text such as `1850-01-01`. 1.6 wrote -1 for the early ones, and for the late ones, such as
  `LocalDate.MAX`, a number that Excel shows as `####`. Functions such as `MAX` skip them.
- **`nextCell()` after `cell("D1")`** goes to E1. In 1.6, `cell(...)` did not change where the row went on.
- **ZIP codes** with five digits show as `12345`. 1.6 showed `00001-2345`.
- **`withSheetName`** renames the sheet: `sheet("Data")` then finds it by its new name, and its old name starts another
  sheet. In 1.6 it was the other way round.
- **Codes such as `_x0041_` in texts** show as they are in `.xlsx` files, also in headers. 1.6 let Excel show `A`. If you wrote a
  code on purpose, such as `_x000a_` for a line break, use the character itself, as in `"\n"`. POI does not read such codes in names, so for
  a sheet `_x0041_` the created workbook has `getSheet("_x005F_x0041_")`.
- **Autosized columns** are a little wider, because Excel showed some values as `#####`.
- **Table names** follow the order in which the tables were added. In 1.6 they were numbered sheet by sheet, and in
  no fixed order within a sheet, so check formulas that use table names.
- **Links after the first 65,530 of a sheet** are plain text, because Excel does not open a file with more.

## Workarounds you can remove

These failed in 1.6 and work now:

- `havingValue` with a value of another type than before.
- `nextCell()`, `startTable()` or `autosize()` right after `cell("B2")` on a new row.
- `autosize()` with `EXCEL_STREAM`.
- Formulas that start with an equals sign.
- `null` in a `URL` column of a report.
- Reports that return to a sheet after one on another sheet. 1.6 wrote them over the rows that were there.
- `cell("AAA1")` and other columns after ZZ.
- Calling `as(...)` on a cell only to make its styling show.
- `withSheetName` with characters that Excel does not allow.
- Opening a file and closing the workbook around `createWorkbook()`, only to save it. `writeTo(path)` does all of it, and
  keeps a file that is already there until the new one is complete.
- One `autosize(0)` for each column. `sheet.autosize()` sizes them all.
