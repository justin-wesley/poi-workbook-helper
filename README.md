# poi-workbook-helper

Creates Excel workbooks with fluent builders, or from annotated classes, on top of [Apache POI](https://poi.apache.org).

What it adds to plain POI:

- Rows and cells follow each other, so there are no indexes to count.
- Styles are defined once by name and can be combined. Cells that look the same share one POI style.
- An annotated class or record becomes a titled Excel table, with a format for each type of value.
- In `.xlsx` files, tables and links that Excel would refuse fail with an exception that says which one is wrong.

The result is an ordinary POI `Workbook`, so anything that is missing here can still be done with POI. The library only
writes workbooks; it does not read them.

## Adding it to a project

It needs Java 17 or newer and brings Apache POI 6.0.1 with `poi-ooxml-lite`. It does not work with older versions of POI, so do not pin one. If your own code uses Excel schema classes (`org.openxmlformats…`)
that are missing there, add `poi-ooxml-full` and exclude `poi-ooxml-lite`, because both contain the same classes.

There is no release yet. Every change on `main` publishes a snapshot to Maven Central's snapshot repository, which has
to be added by name:

```kts
repositories {
    mavenCentral()
    maven("https://central.sonatype.com/repository/maven-snapshots/") {
        mavenContent { snapshotsOnly() }
    }
}

dependencies {
    implementation("com.wesleyhome.poi:poi-workbook-helper:1.0.0-SNAPSHOT")
}
```

With Maven:

```xml
<repositories>
    <repository>
        <id>central-snapshots</id>
        <url>https://central.sonatype.com/repository/maven-snapshots/</url>
        <releases><enabled>false</enabled></releases>
        <snapshots><enabled>true</enabled></snapshots>
    </repository>
</repositories>

<dependency>
    <groupId>com.wesleyhome.poi</groupId>
    <artifactId>poi-workbook-helper</artifactId>
    <version>1.0.0-SNAPSHOT</version>
</dependency>
```

The API still changes between snapshots.

## Quick start: a sheet cell by cell

<!-- sample: SalesQuickStart.java -->
```java
import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.WorkbookGenerator;
import org.apache.poi.ss.usermodel.IndexedColors;

import java.io.IOException;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

public class SalesQuickStart {

    record Sale(String region, LocalDate date, double amount) {
    }

    public static void main(String[] args) throws IOException {
        write(Path.of("sales.xlsx"));
    }

    static void write(Path file) throws IOException {
        List<Sale> sales = List.of(
            new Sale("North", LocalDate.of(2026, 1, 5), 1200),
            new Sale("South", LocalDate.of(2026, 1, 9), 950),
            new Sale("West", LocalDate.of(2026, 1, 12), 1475));

        SheetGenerator sheet = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styles -> styles
                .withBoldFont()
                .withFontSize(16)
                .withFontColor(IndexedColors.DARK_BLUE)
                .as("title"))
            .sheet("Sales");

        sheet.nextCell().havingValue("January sales").usingStyle("title");

        // The table starts two rows below the title, and ends at the last cell that was written.
        sheet.nextRow().nextRow().startTable()
            .generateCells(List.of("Region", "Date", "Amount"), CellGenerator::havingValue);
        for (Sale sale : sales) {
            sheet.nextRow()
                .nextCell().havingValue(sale.region())
                .nextCell().havingValue(sale.date())
                .nextCell().havingValue(sale.amount()).withCurrencyFormat();
        }
        sheet.endTable(TableStyle.TABLE_STYLE_MEDIUM_2);
        sheet.autosize().writeTo(file);
    }
}
```

![A sheet with the title "January sales" in large blue letters, and below it a blue striped table with the columns Region, Date and Amount and three rows.](docs/images/sales.png)

`createWorkbook()` instead of `writeTo` returns the POI `Workbook`, to change it further before you save it.

For totals, `sumOfPreviousXRows(3)` sums the three cells above, and `withFormula("AVERAGE(C4:C6)")` takes any formula.

## Quick start: a report from a record

`ReportGenerator.createReport(orders, Order.class)` takes any record: each component becomes a column, and the report is
named after the record. Annotations change the names, formats and links. As soon as one member has `@ReportColumn`, only
those that have it are columns. Fields and methods of a class with `@Report` work as well.
A Kotlin data class works like a record, but not its unsigned numbers and other value classes, which Java cannot tell from the
number or object inside. Without annotations such a class is refused, and `@ReportColumn val count: UInt` writes the inner
number, which is negative for a large one. Annotate a function instead, such as `@ReportColumn fun countText() = count.toString()`.

<!-- sample: OrdersQuickStart.java -->
```java
import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.io.IOException;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

public class OrdersQuickStart {

    @Report(sheetName = "Orders", title = "January orders")
    record Order(
        @ReportColumn int number,
        // ${this} is the value of the column, so this links to https://example.com/search?q=USB%20cable
        @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/search?q=${this}")
        String product,
        @ReportColumn(columnHeader = "Ordered on") LocalDate ordered,
        @ReportColumn(columnType = ColumnType.CURRENCY) double price
    ) {
    }

    public static void main(String[] args) throws IOException {
        write(Path.of("orders.xlsx"));
    }

    static void write(Path file) throws IOException {
        List<Order> orders = List.of(
            new Order(1, "USB cable", LocalDate.of(2026, 1, 5), 12),
            new Order(2, "Keyboard", LocalDate.of(2026, 1, 9), 80),
            new Order(3, "Monitor", LocalDate.of(2026, 1, 12), 249));

        ReportGenerator.createReport(orders, Order.class).writeTo(file);
    }
}
```

![A sheet with the title "January orders" and a purple striped table with the columns NUMBER, PRODUCT, Ordered on and PRICE. The three product names are links.](docs/images/orders.png)

`ColumnType` lists the formats a column can have. Without one, the format follows from the Java type. For any other, set
`numberFormat` to one in the notation of Excel, such as `@ReportColumn(numberFormat = "0.00 \"kg\"")`.

A `description` in `@Report` adds a smaller line below the title. `totalFunction = TotalsRowFunction.SUM` in
`@ReportColumn` adds a totals row to the table; every other component of the record that is to stay a column then needs
`@ReportColumn` too. To put several reports into one workbook, call `applyReport` for each of the others before
`writeTo`.

`ReportGenerator.into(workbook).applyReport(orders, Order.class)` adds a report to a `WorkbookGenerator` that also has sheets
of your own. If it already has a sheet with the name of the report, the report starts below what is there. Afterwards,
`workbook.nextRow()` goes to the row below the report. A report can use the named styles of the workbook, and formulas can
refer to the tables and sheets of both. `nextToOtherSheets` in
[`ReportLayoutExamples`](examples/src/main/java/com/wesleyhome/poi/examples/ReportLayoutExamples.java) shows it.

## Kotlin

With the module `poi-workbook-helper-kotlin`, nested blocks describe a workbook. It needs Kotlin 2.2 or newer, and brings the
Java library with it:

```kts
implementation("com.wesleyhome.poi:poi-workbook-helper-kotlin:1.0.0-SNAPSHOT")
```

Declare only this one. If you need to declare both, give them the same version, or a call can fail with a `NoSuchMethodError`.

<!-- sample: KotlinQuickStart.kt -->
```kotlin
import com.wesleyhome.poi.api.TableStyle
import com.wesleyhome.poi.kotlin.CellRef
import com.wesleyhome.poi.kotlin.rgb
import com.wesleyhome.poi.kotlin.workbook
import java.nio.file.Path

fun writeSales(file: Path) {
    val sales = mapOf("North" to 1200, "South" to 950, "West" to null)

    workbook {
        val title = style("title") { bold(); fontSize(16); fontColor(rgb("#1F4E79")) }
        val rate: CellRef

        sheet("Rates") {
            row { cell("Euros for a dollar"); rate = cell(0.92) }
        }
        sheet("Sales") {
            row { cell("January sales", title) }
            skipRows()
            table("Sales", TableStyle.TABLE_STYLE_MEDIUM_2) {
                header("Region", "Dollars", "Euros")
                for ((region, amount) in sales) {
                    row {
                        cell(region)
                        val dollars = cell(amount) { currency() }
                        formula("$dollars*$rate") { format("#,##0.00") }
                    }
                }
                totals("Total") { sum("Dollars"); sum("Euros") }
            }
            autosize()
        }
    }.writeTo(file)
}
```

- **Positions are those that Excel shows.** Rows count from 1, and columns are letters, as in `row(from = "C")`,
  `cell("H1", "Best sale")` and `autosize("A", "B")`.
- **Every row and table goes below the last one**, also after a cell at an address. A cell that is written twice throws.
- **`cell` and `formula` return where the cell is**, for the text of a formula. On another sheet, its name comes with it:
  `$rate` above becomes `Rates!B1`. Two of them make a range, as in `formula("SUM(${first..last})")`.
- **Tables start with their `header`**, and `totals` refer to its texts. A wrong one throws in the line where it is.
- **`report(orders)` adds a report** on a data class, with a column for each property in its constructor. It goes to the sheet
  with the name of the class, and a `sheet` block with that name goes on below it. Annotations change the columns, as in
  `@ReportColumn(numberFormat = "0.0") val weight: Double`. Then only the properties that have one are columns.
- **Name the table of a report to use it in formulas.** `SUM(Orders[AMOUNT])` needs `@Report(tableName = "Orders")` on the data
  class, because otherwise the table is called `Table1`, `Table2` and so on. All properties stay columns. For a class that you
  cannot annotate, pass a configuration that names the table, as `orders` in
  [`KotlinExamples`](examples/src/main/kotlin/com/wesleyhome/poi/examples/kotlin/KotlinExamples.kt) does for its customers.
- **Pass the value inside a value class** to a cell, as in `cell(price.cents)`. The object itself is refused. Unsigned numbers
  work in cells, but a data class with one needs a function with `@ReportColumn` that returns it as another type.
- **`generator` is the Java API** of a workbook, sheet, row or cell, for everything else. There rows and columns count from 0.
  Rows that it adds at the end of a sheet count for the blocks as well, also if it only looks one up, as in
  `generator.cell("A9")`.

## File formats

| `WorkbookType` | File | Notes |
| --- | --- | --- |
| `EXCEL_OPEN` (default) | `.xlsx` | Supports everything. |
| `EXCEL_STREAM` | `.xlsx` | For large sheets, see [below](#very-large-sheets). Supports everything as well. |
| `EXCEL_BIN` | `.xls` | The format of Excel 97 to 2003. Tables are left out. |

The type goes to `WorkbookGenerator.createNewWorkbook` or `createSheet`. Reports need one of the `.xlsx` types.

### Very large sheets

`EXCEL_STREAM` alone saves most of the memory, because POI then keeps only the latest rows. The builders still keep all of theirs, unless you
generate them with `streamRows`. Then the memory does not grow with the number of rows:

<!-- sample: StreamedRowsQuickStart.java -->
```java
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;

import java.io.IOException;
import java.nio.file.Path;

public class StreamedRowsQuickStart {
    record Order(String name, double amount) {
    }

    static void write(Iterable<Order> orders, Path file) throws IOException {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Orders");
        sheet.nextRow().nextCell().havingValue("Name").nextCell().havingValue("Amount");
        sheet.autosize()
            .streamRows(orders, (row, order) -> row
                .nextCell().havingValue(order.name())
                .nextCell().withCurrencyFormat().havingValue(order.amount()));
        sheet.writeTo(file);
    }
}
```

- **The function runs later**, each time that a workbook is created. The orders must still be readable then, and an exception comes from
  `writeTo`. The file that was there stays as it was.
- **It writes one row for each item**, and cannot change anything else, such as another row or a named style. In Java, it cannot throw
  checked exceptions, so wrap them.
- **These rows come last on their sheet.** What is above can still change, but nothing can go below.
- **A table can contain them.** Call `startTable()` on the first header, then `streamRows`, then `endTable(...)`, with a name, a style and
  totals as for any table. It ends at the last item, with the totals row below. Without items, it has one blank row.
- **`streamRowsFrom(repository::streamAll, ...)`** takes a function that opens a `Stream`, and closes it afterwards. It is
  called for each workbook, so it must open the source itself. With `reader::lines` of a reader that is open already, a second workbook
  would have none of these rows.
- **Only `EXCEL_STREAM` keeps the memory flat**, except for links and merged cells, which POI keeps. The other types can use `streamRows`
  too, but POI has their whole workbook in memory. `EXCEL_STREAM` needs a temporary file instead, with about 50 to 70 bytes for a cell with a number or a short text.
- **For 500,000 rows of ten short texts**, a heap of 24 MB was enough as a streamed report, and 832 MB with normal rows in an `EXCEL_STREAM` workbook. This was measured
  on JDK 17.0.17 with [`MemoryComparison`](examples/src/test/java/com/wesleyhome/poi/examples/website/MemoryComparison.java).

In Kotlin, it is `streamRows(orders) { order -> cell(order.name); cell(order.amount) }` in a `sheet` block, also for a `Sequence`.
In a `table` block, it goes below the `header`, and `totals` can follow.

**Reports** can do the same with their records, as in `ReportGenerator.createStreamedReportFrom(repository::streamAll, Order.class).writeTo(file)`.
`createStreamedReport(orders, Order.class)` takes an `Iterable`, and `ReportGenerator.into(workbook)` has `applyStreamedReport` and
`applyStreamedReportFrom` for a workbook with other sheets, best one of the type `EXCEL_STREAM`. In Kotlin, `streamedReport(orders)` and
`streamedReportFrom({ repository.streamAll() })` go into the `workbook` block. The file is the same as that of `createReport`. Use it
for many records, because it has its price:

- **A bad record fails late.** `createReport` reads all records at once, before it writes anything. Here, `writeTo` fails in the middle, but
  names the record in the same way and keeps the file that was there. Mistakes in annotations still fail at once, and so do those in a
  configuration, except in an overridden `applyStyleAndValueToCell`, which runs for each record.
- **Getters and formatters run each time** that a workbook is created. They cannot change the workbook, or define styles.
- **The report comes last on its sheet**, so another one cannot go below it.
- **Links stay in memory.** Excel takes 65,530 of them on a sheet, and later values are written without one.

## Good to know

- **Named styles build on each other.** After `as("note")`, further styling adds to that style, and `as("urgent")` saves
  the result as a style of its own. Call `reset()` in between to start the next style from nothing. For several styles that build on
  the same one, start each with `usingStyle("note")`.
- **Each workbook has its own named styles**, next to the built-in ones. To share them, put their definitions into a method and call it for
  every workbook.
- **A style name must exist** when the workbook is created, or `createWorkbook()` throws and names the cell. The style may
  be defined after the cell that uses it. `BuiltInStyles` has the names of those that every workbook has.
- **Text in a number format needs quotes.** `withNumberFormat("0.00 \"kg\"")` shows 1.5 as `1.50 kg`. Without the quotes, `g`
  would be a part of a date, and Excel would not open the file. The common mistakes of this kind are refused at once.
- **Dates look like dates.** A `LocalDate`, `LocalDateTime` or `LocalTime` shows as `1/15/26`, `1/15/26 13:45` or `13:45` unless a style
  of the cell has a number format. `withDateTimeFormat()` shows `1/15/26 1:45 PM`. An `Instant` is written as text,
  because its date depends on the time zone: use `instant.atZone(zone)`.
- **Currency shows whole dollars.** `withCurrencyFormat()` and `ColumnType.CURRENCY` show 12.75 as `$13`. To show cents,
  use `withAccountingFormat()` or `ColumnType.ACCOUNTING`.
- **Styling set on a cell comes last.** Methods such as `withFontColor` change only that cell, on top of its named style.
  It does not matter which of them is called first.
- **Colors can be any RGB color.** Where a method takes one of the `IndexedColors`, it also takes an `RgbColor`, such as
  `RgbColor.of("#1F4E79")`. The `.xls` format has only 56 colors, so there it becomes the nearest one.
- **Tables need proper headers.** The top row of a table must hold different texts, ignoring case, of at most 255
  characters each, and there must be at least one row below it. A table cannot contain merged cells.
  `createWorkbook()` fails otherwise. For a date or number as a header, use its text, as in `havingValue(year.toString())`.
- **Merged cells show only the first of them.** `createWorkbook()` fails if one of the others has a value other than an empty
  text, because nobody could see it, but formulas would still use it.
- **A totals row goes below the table.** `endTable(style, TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM))`
  adds it to the table that ends there, and the next row comes after it. A total has the number format of its column.
- **Formulas can refer to tables by name.** `endTable(new DefaultTableConfiguration(style).withName("Sales"))` names a
  table. Then `SUM(Sales[Amount])` works in any cell, and `[@Price]*[@Quantity]` inside the table. Tables without a
  name are `Table1`, `Table2` and so on. `EXCEL_BIN` has no tables, so such a formula throws there.
- **`LET` and `LAMBDA` work only with `EXCEL_STREAM`**, because POI cannot read them. Use the form of the file:
  `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)` for `LET(x,1,x+1)`, and `_xlfn.LAMBDA(...)`.
- **Reports can calculate columns.**
  `@CalculatedColumn(header = "AMOUNT", formula = "[@QUANTITY]*[@[UNIT PRICE]]", columnType = ColumnType.CURRENCY)` on the
  record adds the column `AMOUNT` after the columns of the record. The formula refers to other columns by their headers. It is
  the same text in every row, so write `[@QUANTITY]` and not `B2`, which would be the cell B2 in all rows. If the formula
  has to differ from row to row, return it from a column of the type `ColumnType.FORMULA`. `@Report(tableName = "Orders")`
  names the table of a report, for `SUM(Orders[AMOUNT])` in another one. Two reports in one workbook cannot have the same
  table name.
- **Ranges without a table can have stripes.** `withBanding("A1:D20", Banding.rows(color).skippingHeaderRows(1))` colors
  every other row, also after sorting in Excel. It works in all file formats.
- **Rows and columns can stay in view.** `sheet.withFrozenRows(1).withFrozenColumns(1)` freezes the top row and the first
  column. `@Report(freezeHeader = true)` does it for the header of a report and what is above it. Nothing can be
  above that report on its sheet.
- **Cells can accept only certain values.** `sheet.withValidation("B2:B100", Validation.list("Open", "Closed"))` offers a list.
  Numbers, dates, the length of a text and formulas can be checked too. Excel checks what a user types, not what is written
  or pasted.
- **Sheets can say how they are printed.** `sheet.withPrintSetup(PrintSetup.landscape().fitToWidth().withRepeatedRows("1:1"))`
  puts all columns on one page and the first row on every page. Paper size, margins, a print area, headers and footers work the
  same way.
- **Reports have a fixed column order.** Columns with a `columnIdentifier` such as `"C"` go there. The others follow
  after the last of these, and do not fill gaps before it: first fields and record components in the order of the
  source, then methods by name.
- **Links escape their values.** In `urlFormattingText`, a value is escaped unless it is at the very start of the
  address. Write `${raw:property}` or `${raw:this}` for a value that contains a path, and always for a host or a port.
- **`.xls` files leave tables out** without an error: the cells are written, but no filter buttons or stripes.
- **Array constants can be wrong in `.xls` files**, because of how POI writes them. `SUM({1,2,3})` works, as do others with common functions such as
  `INDEX` or `VLOOKUP`, but `GCD({4,6})` shows `#N/A` or a wrong number. `.xlsx` files are not affected.
- **Streamed workbooks have the same tables, totals and reports** as `EXCEL_OPEN` ones, also if POI does not have the rows any more.

## Examples

`./gradlew :examples:run` writes a workbook for each of these to `examples/build/workbooks`.

- [`Examples`](examples/src/main/java/com/wesleyhome/poi/examples/Examples.java): runs all others, and has a short example of a sheet and of a report on a class.
- [`ValueExamples`](examples/src/main/java/com/wesleyhome/poi/examples/ValueExamples.java): types of values, formulas, and cells by address.
- [`StyleExamples`](examples/src/main/java/com/wesleyhome/poi/examples/StyleExamples.java): named, combined and inline styles, number formats, borders and merged cells.
- [`LayoutExamples`](examples/src/main/java/com/wesleyhome/poi/examples/LayoutExamples.java): start positions, sizes, hidden columns, frozen rows and columns, cells that accept only certain values, printing, and sheets and rows from data.
- [`TableExamples`](examples/src/main/java/com/wesleyhome/poi/examples/TableExamples.java): tables, several on one sheet, with a totals row, without colors, in a streamed workbook, and with rows that are never all in memory.
- [`FormatExamples`](examples/src/main/java/com/wesleyhome/poi/examples/FormatExamples.java): `.xls` files, streaming, and rows that are never all in memory.
- [`ReportColumnExamples`](examples/src/main/java/com/wesleyhome/poi/examples/ReportColumnExamples.java): column types, formatters, links, totals, calculated columns, column order, columns from methods, and records without annotations.
- [`ReportLayoutExamples`](examples/src/main/java/com/wesleyhome/poi/examples/ReportLayoutExamples.java): report styles, headings, records that are never all in memory, several reports on one or more sheets, and reports next to other sheets.
- [`KotlinExamples`](examples/src/main/kotlin/com/wesleyhome/poi/examples/kotlin/KotlinExamples.kt): an invoice, a table with totals, reports, a form, sheets that refer to each other, a calendar, and many rows that are streamed, also in a table and a report, all in Kotlin.

## Building

Needs a JDK 17 or newer to start Gradle, which downloads JDK 17 for the build itself if it is missing.

```
./gradlew build
```

This also runs the [examples](examples/src/main/java/com/wesleyhome/poi/examples), which write their
workbooks to `examples/build/workbooks`.

## Documentation site

From 1.0.0 on, each final release [puts its documentation](#releasing) at
<https://wesleyhome-com.github.io/poi-workbook-helper/>, with the API documentation in [api](https://wesleyhome-com.github.io/poi-workbook-helper/api/).
Before that release, nothing is there. For any other version, build the API documentation yourself:

```
./gradlew apiSite
```

writes the Javadoc of the library and the documentation of the Kotlin module to `build/api-site`, linked with each other, the JDK
and POI. It fails if a link leads nowhere. The start page is [docs/api-site.md](docs/api-site.md).

The menu and the search of the Kotlin pages need a web server, such as the one of JDK 18 or newer, with the absolute path of the folder:

```
jwebserver -d /path/to/poi-workbook-helper/build/api-site
```

Or open `index.html` in a browser from IntelliJ IDEA, which has a server as well.

The home page and the release notes are in [website](website), a [VitePress](https://vitepress.dev) site for the version of
[.node-version](website/.node-version) of Node. After `./gradlew apiSite`, this writes the whole site to `build/site`, with the API documentation in
`api`, and fails if one of its links leads nowhere:

```
cd website
npm ci --ignore-scripts
npm test
npm run build
npm run assemble
```

`npm run dev` shows the pages while you change them, without the API documentation. Pull requests have the whole site as the artifact `site`.

- `bash .github/scripts/rehearse-release-site.sh` builds it as the next release would, into `build/release-site`. Pull requests do this too.
- The version comes from `gradle.properties`, and the release notes and highlights from the [changelog](CHANGELOG.md). Before the first release, the
  home page shows a preview of `[Unreleased]`.
- The code on the home page is in the [tests of the examples](examples/src/test), between `website:start` and `website:end`. They run it, and compare
  its workbooks with [demo.json](website/data/demo.json), which the page draws.
- The site expects to be at `/poi-workbook-helper/`. For a domain of its own, change `BASE` in [links.mjs](website/lib/links.mjs).

The packages of the other sites are in [gradle/package-lists](gradle/package-lists), so that the build does not need these sites.
After an update to another minor version of POI, `apiSite` says which file to save there. A new package of the library goes into
`poi-workbook-helper/element-list`.

## Mutation tests

[PIT](https://pitest.org) changes the library one small step at a time and checks that a test fails. It is not part of
`build`, but CI runs it on every pull request and fails below the score set in the `build.gradle.kts` of the module.

```
./gradlew pitest && bash .github/scripts/pitest-summary.sh
./gradlew pitest -PpitTargets=com.wesleyhome.poi.api.CellNameHelper
```

## Logging

Apache POI logs through the Log4j 2 API. Without a logging provider on the classpath, such as `log4j-core` or
`log4j-to-slf4j`, it prints `Log4j API could not find a logging provider` once. That is harmless.

## License

[Apache License 2.0](LICENSE)

## Releasing

For maintainers. Releases go to Maven Central from GitHub Actions, and a published version can never be changed or
removed.

Set up once:

- An SSH key pair without a passphrase. Its public half is a deploy key of this repository **with write access**, and its
  private half is the secret `RELEASE_DEPLOY_KEY`. The release pushes its commits and tag with it. If `main` is
  protected, deploy keys must be allowed to bypass that.
- The secrets `MAVEN_CENTRAL_USERNAME`, `MAVEN_CENTRAL_PASSWORD`, `SIGNING_KEY` and `SIGNING_KEY_PASSWORD`, which the
  snapshots use as well.
- GitHub Pages, with GitHub Actions as its source, for the [documentation site](#documentation-site). Its environment
  `github-pages` only needs to accept `main`.
- The labels that `pr-changelog.yml` asks for: `build`, `documentation`, `dependencies`, `breaking` and
  `skip-changelog`, next to GitHub's own `bug` and `enhancement`.

For each release:

1. Finish everything in the milestone that is named after the version, such as `1.0.0`. A release without that
   milestone, or with open issues in it, stops before it builds anything. Pre-releases such as `1.0.0-RC1` need none.
2. Check `[Unreleased]` in the [changelog](CHANGELOG.md), which becomes the release notes. A pre-release leaves the entries
   there for the final version. Change the version in this README, and before 1.0.0 also remove what it says
   about there being no release yet.
3. Run **Release To Maven Central** from `main` in the Actions tab. Without input it releases the version in
   `gradle.properties` without `-SNAPSHOT`, and `main` moves on to the next patch version.
4. Update open pull requests from `main`, or their changelog entries can end up in the released section.

A final release then puts its documentation on the [site](https://wesleyhome-com.github.io/poi-workbook-helper/), instead of that
of the version before. If this fails, the release is still complete, and the run stays green with a red job `docs`. Run
**Publish Documentation** from `main` with the version once the cause is fixed. It also publishes an older version again,
but replaces a newer one only if you tick `replace_newer`.

If the run fails, look on the [Central portal](https://central.sonatype.com/publishing/deployments) first. If the version
is published there, do not run the release again, but finish it by hand. The log of the run shows which steps are missing:

1. Check out the commit that the run started from.
2. Set `version` in `gradle.properties` to the released version. In the changelog, rename `[Unreleased]` to that version
   with the date, put an empty `[Unreleased]` above it, and update the links at the end. Commit, and tag the commit, for
   example `v1.0.0`.
3. Set `version` to the next snapshot and commit.
4. Push the tag, and bring both commits to `main`, with a merge if it has moved on.
5. Create the GitHub release from the tag, with that section of the changelog, and close the milestone.
6. Run **Publish Documentation** with the version, unless it is a pre-release.
