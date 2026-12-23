package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.util.DefaultTempFileCreationStrategy;
import org.apache.poi.util.TempFile;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import java.util.function.Consumer;
import java.util.stream.IntStream;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.TableStyle.TABLE_STYLE_LIGHT_9;
import static com.wesleyhome.poi.api.TableStyle.TABLE_STYLE_MEDIUM_2;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.catchThrowable;

/** Tables of streamed workbooks, whose rows POI has forgotten by the time that it creates the table. */
class StreamedTableTest {

    /** POI keeps 100 rows. */
    private static final int MANY = 350;

    private static DefaultTableConfiguration named(String name) {
        return new DefaultTableConfiguration(TABLE_STYLE_MEDIUM_2).withName(name);
    }

    private record Content(String name, Consumer<WorkbookGenerator> writer) {
        @Override
        public String toString() {
            return name;
        }
    }

    private static Content content(String name, Consumer<WorkbookGenerator> writer) {
        return new Content(name, writer);
    }

    static Stream<Content> valid() {
        return Stream.of(
            content("all kinds of totals", workbook -> orders(workbook.sheet("Orders"), MANY, named("Orders").withTotals(TableTotals.labeled("Total")
                .with("Quantity", TotalsRowFunction.SUM).with("Price", TotalsRowFunction.AVERAGE).with("Date", TotalsRowFunction.MAX)
                .withFormula("Amount", "SUM([Amount])/SUM(Orders[Quantity])")))),
            content("the other functions", workbook -> orders(workbook.sheet("Orders"), MANY, named("Orders").withTotals(TableTotals.NONE
                .with("Product", TotalsRowFunction.COUNT).with("Quantity", TotalsRowFunction.MIN).with("Price", TotalsRowFunction.STD_DEV)
                .with("Date", TotalsRowFunction.MIN).with("Amount", TotalsRowFunction.SUM)))),
            content("a total of nothing", workbook -> workbook.sheet("Empty").startTable().havingValue("a").nextCell().havingValue("b")
                .nextRow().nextCell().nextCell().endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled("x").with("b", TotalsRowFunction.AVERAGE))),
            content("a table without a style and a name", workbook -> table(workbook.sheet("Plain").cell("C5"), MANY, new DefaultTableConfiguration(TableStyle.NONE))),
            content("the default style", workbook -> table(workbook.sheet("Default").cell("A1"), 1, new DefaultTableConfiguration(null))),
            content("several tables on several sheets, with references to later ones", workbook -> {
                workbook.sheet("Summary").nextCell().withFormula("SUM(Second[a])+SUM(First[a])").nextCell().withFormula("ROWS(Orders)")
                    .nextCell().withFormula("Orders[[#Totals],[Amount]]");
                table(workbook.sheet("Data").cell("A1"), MANY, named("First"));
                table(workbook.sheet("Data").cell("D10"), MANY, named("Second").withTotals(TableTotals.NONE.with("a", TotalsRowFunction.SUM)));
                table(workbook.sheet("Data").cell("A500"), 3, new DefaultTableConfiguration(TABLE_STYLE_LIGHT_9));
                orders(workbook.sheet("Later"), MANY, named("Orders").withTotals(TableTotals.NONE.with("Amount", TotalsRowFunction.SUM)));
            }),
            content("rows below the totals, further than POI remembers", workbook -> {
                table(workbook.sheet("Data").cell("A1"), 2, named("Items").withTotals(TableTotals.labeled("Total").with("b", TotalsRowFunction.SUM)));
                IntStream.range(0, MANY).forEach(i -> workbook.nextRow().nextCell().havingValue(i));
            }),
            content("a column with another formula in its last row", workbook -> {
                orders(workbook.sheet("Orders"), MANY, named("Orders"));
                workbook.sheet("Orders").cell(MANY, 4).withFormula("[@Quantity]");
            }),
            content("a column with a value in its last row", workbook -> {
                orders(workbook.sheet("Orders"), MANY, named("Orders"));
                workbook.sheet("Orders").cell(MANY, 4).havingValue("[@Quantity]*[@Price]");
            }),
            content("a column that ends early", workbook -> {
                orders(workbook.sheet("Orders"), MANY, null);
                workbook.sheet("Orders").cell(MANY + 1, 4).endTable(named("Orders"));
            }),
            content("a missing row between equal formulas", workbook -> {
                SheetGenerator sheet = workbook.sheet("Orders");
                sheet.cell("A1").havingValue("a").startTable();
                sheet.cell("B1").havingValue("b");
                sheet.cell("B2").withFormula("[@a]");
                sheet.cell("B4").withFormula("[@a]").endTable(named("Orders"));
            }),
            content("a formula that is another one in the next row", workbook -> {
                SheetGenerator sheet = workbook.sheet("Orders");
                sheet.startTable().havingValue("a").nextRow().nextCell().withFormula("ROWS(Orders)+D2").nextRow().nextCell().withFormula("ROWS(Orders)+D2")
                    .endTable(named("Orders"));
            }),
            content("a table that is marked from its last cell", workbook -> {
                workbook.sheet("Upwards").cell("B120").havingValue(1).startTable();
                workbook.sheet("Upwards").cell("A1").havingValue("a");
                workbook.sheet("Upwards").cell("B1").havingValue("b");
                workbook.sheet("Upwards").cell("A1").endTable(named("Up"));
            }),
            content("texts that look like codes, and special characters", workbook -> {
                SheetGenerator sheet = workbook.sheet("_x0041_ sheet");
                sheet.startTable().generateCells(List.of("_x0041_", "two\nlines", "a\r\nb", " spaces ", "[#'@]", "\uD83D\uDE00"), CellGenerator::havingValue);
                IntStream.range(0, MANY).forEach(i -> sheet.nextRow().generateCells(List.of(i, i, i, i, i, i), CellGenerator::havingValue));
                sheet.endTable(named("_x0042_").withTotals(TableTotals.NONE.with(0, TotalsRowFunction.SUM).with(1, TotalsRowFunction.SUM)
                    .with(2, TotalsRowFunction.SUM).with(3, TotalsRowFunction.SUM).with(4, TotalsRowFunction.SUM).withLabel(5, "_x0043_")));
                workbook.sheet("Other").nextCell().withFormula("SUM(_x0042_['_x0041_])+SUM('_x0041_ sheet'!A2:A3)");
            }),
            content("a link as a header", workbook -> workbook.sheet("Links").startTable().havingValue(new Link("https://example.com", "Site"))
                .nextRow().nextCell().havingValue(1).endTable(named("Links"))),
            content("a report", workbook -> ReportGenerator.into(workbook).applyReport(sales(MANY), Sale.class)),
            content("reports below each other, next to a table", workbook -> {
                table(workbook.sheet("Sales").cell("H1"), 5, named("Beside"));
                ReportGenerator.into(workbook).applyReport(sales(MANY), Sale.class).applyReport(List.of(), Plain.class);
                workbook.sheet("Summary").nextCell().withFormula("SUM(Sales[Amount])");
            }));
    }

    static Stream<Content> invalid() {
        return Stream.of(
            content("the same header twice", workbook -> twoColumns(workbook, "Name", "NAME")),
            content("a header that is too long", workbook -> twoColumns(workbook, "Name", "x".repeat(256))),
            content("a value over a total", workbook -> {
                table(workbook.sheet("Data").cell("A1"), MANY, named("Items").withTotals(TableTotals.NONE.with("b", TotalsRowFunction.SUM)));
                workbook.sheet("Data").cell(MANY + 1, 1).havingValue("other");
            }),
            content("a formula over a total", workbook -> {
                table(workbook.sheet("Data").cell("A1"), MANY, named("Items").withTotals(TableTotals.NONE.with("b", TotalsRowFunction.SUM)));
                workbook.sheet("Data").cell(MANY + 1, 1).withFormula("1+1");
            }),
            content("a total below a number instead of a header", workbook -> {
                table(workbook.sheet("Data").cell("A1"), MANY, named("Items").withTotals(TableTotals.NONE.with("b", TotalsRowFunction.SUM)));
                workbook.sheet("Data").cell("B1").havingValue(1);
            }),
            content("a label that is too long", workbook -> table(workbook.sheet("Data").cell("A1"), 2, named("Items").withTotals(TableTotals.labeled("x".repeat(40_000))))),
            content("merged cells under a value", workbook -> {
                table(workbook.sheet("Data").cell("A1"), 2, named("Items"));
                workbook.sheet("Data").cell("A2").mergeWithNextXCells(1);
            }),
            content("a reference in a formula that is not closed", workbook -> {
                table(workbook.sheet("Data").cell("A1"), 2, named("Items"));
                workbook.sheet("Other").nextCell().withFormula("SUM(Items[a]");
            }),
            content("a formula of a totals row that is not closed", workbook ->
                table(workbook.sheet("Data").cell("A1"), 2, named("Items").withTotals(TableTotals.NONE.withFormula(0, "SUM([a]")))),
            content("a formula that is not closed", workbook -> workbook.sheet("Data").nextCell().withFormula("SUM(1,2")),
            content("a formula with two operators", workbook -> workbook.sheet("Data").nextCell().withFormula("1+*2")),
            content("a formula with half of an address", workbook -> workbook.sheet("Data").nextCell().withFormula("SUM(Data!A")),
            content("a reference to a table that is not there", workbook -> workbook.sheet("Data").nextCell().withFormula("SUM(Items[a])")),
            content("a reference to a column that is not there", workbook -> {
                table(workbook.sheet("Data").cell("A1"), 2, named("Items"));
                workbook.sheet("Other").nextCell().withFormula("SUM(Items[c])");
            }));
    }

    @ParameterizedTest
    @MethodSource("valid")
    void isTheSameAsInAWorkbookInMemory(Content content) {
        Workbook streamed = saveAndReopen(written(WorkbookType.EXCEL_STREAM, content).createWorkbook());
        Workbook inMemory = saveAndReopen(written(WorkbookType.EXCEL_OPEN, content).createWorkbook());

        assertThat(describe(streamed)).isEqualTo(describe(inMemory)).anyMatch(line -> line.contains("<"));
    }

    @ParameterizedTest
    @MethodSource("invalid")
    void isRefusedForTheSameReasonAsInAWorkbookInMemory(Content content, @TempDir Path directory) {
        Throwable streamed = TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()), () -> failure(WorkbookType.EXCEL_STREAM, content));
        Throwable inMemory = failure(WorkbookType.EXCEL_OPEN, content);

        assertThat(streamed).isInstanceOf(IllegalArgumentException.class).hasSameClassAs(inMemory).hasMessage(inMemory.getMessage());
        assertThat(directory).isEmptyDirectory();
    }

    @Test
    void hasTheNamesOfItsHeadersAlthoughTheyAreFlushed() throws IOException {
        try (SXSSFWorkbook workbook = (SXSSFWorkbook) written(WorkbookType.EXCEL_STREAM,
            content("", generator -> table(generator.sheet("Data").cell("A1"), MANY, named("Items")))).createWorkbook()) {
            assertThat((Row) workbook.getSheet("Data").getRow(0)).isNull();

            assertThat(workbook.getXSSFWorkbook().getTable("Items").getColumns()).extracting("name").containsExactly("a", "b");
        }
    }

    @ParameterizedTest
    @ValueSource(ints = {0, 1000})
    void canBeCreatedAgainWithOtherContent(int moreRows) {
        WorkbookGenerator generator = written(WorkbookType.EXCEL_STREAM,
            content("", workbook -> orders(workbook.sheet("Orders"), MANY, named("Orders").withTotals(TableTotals.labeled("Total").with("Amount", TotalsRowFunction.SUM)))));
        List<String> first = describe(saveAndReopen(generator.createWorkbook()));

        assertThat(describe(saveAndReopen(generator.createWorkbook()))).isEqualTo(first);

        generator.sheet("Orders").cell("A1").havingValue("Changed");
        IntStream.range(0, moreRows).forEach(i -> generator.sheet("Orders").nextRow().nextCell().havingValue(i));
        XSSFSheet changed = (XSSFSheet) saveAndReopen(generator.createWorkbook()).getSheet("Orders");
        assertThat(changed.getTables().get(0).getColumns()).first().extracting("name").isEqualTo("Changed");
        assertThat(changed.getLastRowNum()).isEqualTo(MANY + 1 + moreRows);
    }

    @Test
    void leavesNoTemporaryFilesIfItIsRefused(@TempDir Path directory) {
        WorkbookGenerator generator = written(WorkbookType.EXCEL_STREAM, content("", workbook -> {
            orders(workbook.sheet("Orders"), MANY, named("Orders"));
            twoColumns(workbook, "Name", "NAME");
        }));

        TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()), () -> {
            assertThatIllegalArgumentException().isThrownBy(generator::createWorkbook).withMessageContaining("same header");
            return null;
        });

        assertThat(directory).isEmptyDirectory();
    }

    private static WorkbookGenerator written(WorkbookType type, Content content) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        content.writer().accept(workbook);
        return workbook;
    }

    /** What is refused, in endTable or in createWorkbook. */
    private static Throwable failure(WorkbookType type, Content content) {
        return catchThrowable(() -> written(type, content).createWorkbook());
    }

    /** Five columns from A1 on, the last with a formula. */
    private static void orders(SheetGenerator sheet, int rows, TableConfiguration table) {
        sheet.autosize().startTable().generateCells(List.of("Product", "Quantity", "Price", "Date", "Amount"), CellGenerator::havingValue);
        for (int i = 1; i <= rows; i++) {
            sheet.nextRow().generateCells(List.of("Product " + i, i, i * 1.5), CellGenerator::havingValue)
                .nextCell().withDateFormat().havingValue(LocalDate.of(2026, 1, 1).plusDays(i))
                .nextCell().withCurrencyFormat().withFormula("[@Quantity]*[@Price]");
        }
        if (table != null) {
            sheet.endTable(table);
        }
    }

    /** The columns a and b. */
    private static void table(CellGenerator start, int rows, TableConfiguration table) {
        SheetGenerator sheet = start.sheet();
        int row = start.rowNum();
        int column = start.columnNum();
        start.havingValue("a").startTable();
        sheet.cell(row, column + 1).havingValue("b");
        for (int i = 1; i <= rows; i++) {
            sheet.cell(row + i, column).havingValue(i);
            sheet.cell(row + i, column + 1).havingValue(i * 2);
        }
        sheet.cell(row + rows, column + 1).endTable(table);
    }

    private static void twoColumns(WorkbookGenerator workbook, String first, String second) {
        workbook.sheet("Bad").startTable().havingValue(first).nextCell().havingValue(second).nextRow().nextCell().nextCell().endTable(named("Bad"));
    }

    @Report(sheetName = "Sales", title = "All sales", tableName = "Sales")
    @CalculatedColumn(header = "Amount", formula = "[@Quantity]*[@Price]", columnType = ColumnType.CURRENCY, totalFunction = TotalsRowFunction.SUM)
    record Sale(@ReportColumn String product, @ReportColumn(columnHeader = "Quantity") int quantity,
                @ReportColumn(columnHeader = "Price", columnType = ColumnType.CURRENCY) double price) {
    }

    @Report(sheetName = "Sales")
    record Plain(String name) {
    }

    private static List<Sale> sales(int count) {
        return IntStream.rangeClosed(1, count).mapToObj(i -> new Sale("Product " + i, i, i / 4.0)).toList();
    }

    /** Everything about tables and cells, one line for each. */
    private static List<String> describe(Workbook workbook) {
        List<String> lines = new ArrayList<>();
        for (Sheet sheet : workbook) {
            lines.add(sheet.getSheetName());
            for (XSSFTable table : ((XSSFSheet) sheet).getTables()) {
                lines.add(table.getCTTable().xmlText());
            }
            for (Row row : sheet) {
                for (Cell cell : row) {
                    lines.add(cell.getAddress() + " " + describe(cell) + " " + cell.getCellStyle().getDataFormatString() + " " + sheet.getColumnWidth(cell.getColumnIndex()));
                }
            }
        }
        return lines;
    }

    private static String describe(Cell cell) {
        if (cell.getCellType() == CellType.FORMULA) {
            return "=" + cell.getCellFormula() + " -> " + cell.getNumericCellValue();
        }
        return cell.getCellType() == CellType.STRING ? "'" + cell.getStringCellValue() + "'" : cell.getCellType() + " " + cell;
    }
}
