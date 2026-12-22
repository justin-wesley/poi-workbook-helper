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
| Excel schemas | `ooxml-schemas` 1.4 | `poi-ooxml-full` 6.0.1 |

The group and artifact are still `com.wesleyhome.poi:poi-workbook-helper`.

- On an older Java, loading the library fails with `UnsupportedClassVersionError`.
- If your build names a POI version itself, raise it to 6.0.1. Remove `ooxml-schemas` and `poi-ooxml-schemas`, whose
  classes `poi-ooxml-full` replaces, and do not add `poi-ooxml-lite` next to it.
- Code of yours that calls POI directly has to move from POI 4 to 6 as well. See
  [POI's changes](https://poi.apache.org/changes.html).
- Guava, commons-lang3 and commons-text are no longer on the compile classpath of your project. Declare them if you
  use them.

### API

Most calls compile unchanged. These do not:

- **`new DefaultCellStyler()` and `new DefaultCellStyler(name)` are gone**, because styles now belong to a workbook.

  ```java
  // 1.6
  CellStyler styler = new DefaultCellStyler();
  // 2.0
  CellStyler styler = workbook.cellStyler().reset();
  ```

- **Your own implementation of `CellStyler`** needs the new methods `withFractionFormat()` and
  `withScientificFormat()`.
- **Classes in the `internal` package** changed more than this guide lists.
- **`DefaultReportGenerator` is no longer public, and `create()` is `createWorkbook()`.**

  ```java
  // 1.6
  new DefaultReportGenerator().applyReport(orders, new AnnotatedReportConfiguration<>(Order.class)).create();
  // 2.0
  ReportGenerator.createReport(orders, Order.class).createWorkbook();
  ReportGenerator.createNewWorkbook().applyReport(orders, configuration).createWorkbook();
  ```

- **`initializeSheetName`, `initializeReportTitle`, `initializeReportDescription` and `initializeTableConfiguration`**
  are gone from the report configurations. Override `getReportSheetName`, `getReportTitle`,
  `getReportDescriptionDetail` and `getTableConfiguration`, which are public, instead.
- **`hasReportDescriptionDetails()` is gone.** Return null from `getReportDescriptionDetail()` for a report without a
  description.
- **`TotalsRowFunction` constants have no prefix**: `F_SUM` is `SUM`. `getFunctionEnum()` is gone. As before,
  `totalFunction` has no effect.
- **`createReportTitleStyle()` of `DefaultReportStyler` is gone.** Override `createStyles` instead.
- **After `super.createStyles(styler)` of `DefaultReportStyler`, the styler holds no styling.** In 1.6 it held the
  title's, and `styler.withBackgroundColor(YELLOW).as("DATE")` had no effect. Now it replaces `DATE`, with its format,
  so add `withDateFormat()`.
- **`DerivedFormatter`, `SafeLazyInitializer`, `SupplierInitializer`, `AnnotatedTableConfiguration`,
  `FieldColumnConfiguration`, `MethodColumnConfiguration` and `AbstractAnnotatedColumnConfiguration`** are gone or no
  longer public. For a column of your own, implement `ColumnConfiguration`.

## Throws now

### Fluent API

Unless noted, the exception comes from `createWorkbook()` and names the sheet and the cell or range.

**Table headers must be different texts.** 1.6 wrote tables with other headers, but Excel does not open such a
file without repairing it. Blank headers, numbers, dates, formulas, and headers that differ only in case are refused,
and so is a header with more than 255 characters.

```java
// 1.6
cell.havingValue(2026).startTable();
// 2.0
cell.havingValue("2026").startTable();
```

**Tables cannot overlap or contain merged cells.**

**Tables must be started and ended in pairs**, on the same sheet and for every workbook type. Otherwise there is an
`IllegalStateException`, at the call that is out of place:

- A second `startTable()` before `endTable(...)`. 1.6 printed a message and ignored it.
- A table that is still open in `createWorkbook()`. 1.6 left it out.
- `endTable(...)` without `startTable()`. 1.6 did nothing for `EXCEL_STREAM` and `EXCEL_BIN`, and threw a
  `NullPointerException` for `EXCEL_OPEN`.

**Two sheet names that become the same in Excel** throw in `sheet(...)`. Excel does not allow some characters, and at
most 31 of them, so "a/b" and "a b" are both "a b". 1.6 wrote both to one sheet. If you relied on that, use the same
name for both.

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
- **A formula that cannot be read** in a `FORMULA` column. 1.6 wrote its text. Those with a `[` can refer to a table
  that comes later, so `createWorkbook()` checks them.
- **More records than there are rows** below the header in Excel, which has 1,048,576.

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

**Styling that is set on a cell works.** 1.6 ignored `withBackgroundColor`, `withFontColor`, `isBold`, `notBold`, the
borders and `withHorizontalAlignment`, unless you then called `as` on the cell itself. Leftover calls that never did
anything now show.

```java
CellGenerator cell = sheet.nextCell().havingValue(1);
cell.withBackgroundColor(IndexedColors.YELLOW); // 1.6: no color. 2.0: yellow
```

**Formats add to the named style.** `withDateFormat`, `withDateTimeFormat`, `withIntegerFormat`, `withNumericStyle`,
`withCurrencyFormat`, `withAccountingFormat`, `withWrappedText` and `withNoBackgroundColor` used to replace the cell's
style, and `usingStyle` replaced them. Now what is set on the cell always goes on top of its named style, in whichever
order you call them.

```java
// "total" is bold. 1.6: number format, not bold. 2.0: number format and bold
cell.usingStyle("total").withNumericStyle();
```

`withoutWrappedText()` had no effect on a cell whose named style wraps text. Now it turns the wrapping off.

**`usingStyles` combines more.** In 1.6 the last style removed bold, italic, underline and wrapping of the ones before
it unless it had them too. Now it only does so if it says so, for example with `notBold()`.

**`as(name)` on a cell saves exactly that name.** 1.6 added the name of the style that the cell used, so its look went
to `"mine_total"`.

```java
cell.usingStyle("total").as("mine");
other.usingStyle("mine_total"); // 1.6
other.usingStyle("mine");       // 2.0
```

On the workbook's styler `as` still joins the names: "b" after "a" is saved as `"b_a"`.

**Combined styles have no name.** 1.6 also saved `usingStyles(List.of("BOLD", "DATE"))` on the workbook's styler as
`"DATE_BOLD"`. In 2.0, call `as("DATE_BOLD")` on the result.

A style name that does not exist is not an error in either version: the cell just has no style. So look for the names
you use when a style goes missing.

### Named styles belong to one workbook

1.6 kept named styles for the whole program, so a style defined for one workbook could be used in the next. Now every
workbook starts with only the built-in styles.

```java
void defineStyles(WorkbookGenerator workbook) {
    workbook.cellStyler().reset().withBoldFont().as("total");
}
```

Call such a method for every workbook. In reports, the same goes for a `ReportStyler` that changes a built-in style such
as `DATE`: it affects only the reports that use the styler, not the ones after it.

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

- **`havingValue` follows the new value.** After `havingValue(true)`, `havingValue("true")` writes text, where 1.6 wrote
  a boolean. After `havingValue("x")` or a formula, a number is written as a number, where 1.6 wrote text or a formula.
- **Dates before 1900** are text such as `1850-01-01`. 1.6 wrote -1, which Excel cannot show as a date.
- **`nextCell()` after `cell("D1")`** goes to E1. In 1.6, `cell(...)` did not change where the row went on.
- **ZIP codes** with five digits show as `12345`. 1.6 showed `00001-2345`.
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
