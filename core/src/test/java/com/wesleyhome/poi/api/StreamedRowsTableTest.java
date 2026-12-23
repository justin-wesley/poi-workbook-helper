package com.wesleyhome.poi.api;

import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.UnaryOperator;
import java.util.stream.IntStream;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.TableStyle.TABLE_STYLE_MEDIUM_2;
import static com.wesleyhome.poi.api.WorkbookDescription.describe;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;

/** Tables whose rows are generated while the workbook is written. */
class StreamedRowsTableTest {
    private static final List<String> HEADERS = List.of("Product", "Quantity", "Price", "Date", "Amount");
    private static final TableTotals TOTALS = TableTotals.labeled("Total").with("Quantity", TotalsRowFunction.MAX)
        .with("Price", TotalsRowFunction.AVERAGE).with("Date", TotalsRowFunction.MIN).with("Amount", TotalsRowFunction.SUM);

    private static DefaultTableConfiguration named(String name) {
        return new DefaultTableConfiguration(TABLE_STYLE_MEDIUM_2).withName(name);
    }

    /** POI keeps 100 rows. */
    enum Items {
        NONE(0), ONE(1), MANY(250);

        private final List<Integer> numbers;

        Items(int count) {
            numbers = IntStream.rangeClosed(1, count).boxed().toList();
        }
    }

    enum Way {
        ROWS {
            @Override
            CellGenerator write(SheetGenerator sheet, List<Integer> items, BiConsumer<RowGenerator, Integer> writeRow, TableConfiguration table) {
                items.forEach(item -> writeRow.accept(sheet.nextRow(), item));
                if (items.isEmpty()) {
                    return sheet.nextRow().endTable(table);
                }
                return sheet.endTable(table);
            }
        },
        ITEMS {
            @Override
            CellGenerator write(SheetGenerator sheet, List<Integer> items, BiConsumer<RowGenerator, Integer> writeRow, TableConfiguration table) {
                return sheet.streamRows(items, writeRow).endTable(table);
            }
        },
        STREAM {
            @Override
            CellGenerator write(SheetGenerator sheet, List<Integer> items, BiConsumer<RowGenerator, Integer> writeRow, TableConfiguration table) {
                return sheet.streamRowsFrom(items::stream, writeRow).workbook().endTable(table);
            }
        };

        abstract CellGenerator write(SheetGenerator sheet, List<Integer> items, BiConsumer<RowGenerator, Integer> writeRow, TableConfiguration table);
    }

    private static void writeOrder(RowGenerator row, int i) {
        row.generateCells(List.of("Product " + i, i, i * 1.5), CellGenerator::havingValue)
            .nextCell().withDateFormat().havingValue(LocalDate.of(2026, 1, 1).plusDays(i))
            .nextCell().withCurrencyFormat();
        if (row.getWorkbookType() == WorkbookType.EXCEL_BIN) {
            row.cell().withFormula("B%1$d*C%1$d", row.rowNum() + 1);
        } else {
            row.cell().withFormula("[@Quantity]*[@Price]");
        }
    }

    private static List<String> written(WorkbookGenerator workbook) {
        return describe(saveAndReopen(workbook.createWorkbook()));
    }

    private static WorkbookGenerator orders(WorkbookType type, Way way, Items items, boolean withTotals) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        String reference = type == WorkbookType.EXCEL_BIN ? "SUM(Orders!B4:B5)" : "SUM(Orders[Amount])+ROWS(Orders)";
        workbook.sheet("Before").nextCell().withFormula(reference);
        SheetGenerator sheet = workbook.sheet("Orders").autosize();
        sheet.cell("B2").havingValue("All orders");
        sheet.nextRow().withStartColumn(1).nextCell().startTable();
        sheet.row().generateCells(HEADERS, CellGenerator::havingValue);
        way.write(sheet, items.numbers, (row, i) -> writeOrder(row.withStartColumn(1), i),
            withTotals ? named("Orders").withTotals(TOTALS) : named("Orders"));
        workbook.sheet("After").nextCell().withFormula(reference);
        if (withTotals && type != WorkbookType.EXCEL_BIN) {
            workbook.sheet("After").nextCell().withFormula("Orders[[#Totals],[Amount]]");
        }
        return workbook;
    }

    @GeneratedParametersTest
    void isTheSameAsWithNormalRows(WorkbookType type, Items items, boolean withTotals) {
        List<String> expected = written(orders(type, Way.ROWS, items, withTotals));

        for (Way way : List.of(Way.ITEMS, Way.STREAM)) {
            WorkbookGenerator streamed = orders(type, way, items, withTotals);
            assertThat(written(streamed)).isEqualTo(expected);
            assertThat(written(streamed)).as("the next workbook").isEqualTo(expected);
        }
        assertThat(expected.stream().anyMatch(line -> line.contains("<"))).isEqualTo(type != WorkbookType.EXCEL_BIN);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void hasTheItemsOfEachWorkbook(WorkbookType type) {
        List<Integer> items = new ArrayList<>(List.of(5, 6, 7));
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data");
        sheet.startTable().havingValue("Number");
        sheet.streamRows(items, (row, item) -> row.nextCell().havingValue(item))
            .endTable(named("Numbers").withTotals(TableTotals.NONE.with("Number", TotalsRowFunction.SUM)));

        for (List<Integer> numbers : List.of(List.of(5, 6, 7), List.of(1), List.<Integer>of(), List.of(3, 4))) {
            items.clear();
            items.addAll(numbers);
            Sheet written = saveAndReopen(sheet.createWorkbook()).getSheet("Data");

            int totals = Math.max(numbers.size(), 1) + 1;
            assertThat(written.getLastRowNum()).isEqualTo(totals);
            assertThat(written.getRow(totals).getCell(0).getNumericCellValue()).isEqualTo(numbers.stream().mapToInt(number -> number).sum());
            if (type != WorkbookType.EXCEL_BIN) {
                assertThat(((XSSFSheet) written).getTables().get(0).getCTTable().getRef()).isEqualTo("A1:A" + (totals + 1));
            }
        }
    }

    /** The same table once with and once without streamed rows, also in the second workbook. */
    private static void assertSame(Consumer<SheetGenerator> normal, Consumer<SheetGenerator> streamed) {
        for (WorkbookType type : WorkbookType.values()) {
            List<WorkbookGenerator> workbooks = Stream.of(normal, streamed).map(way -> {
                SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").autosize();
                sheet.nextRow().generateCells(List.of("a", "b"), CellGenerator::havingValue);
                sheet.cell("A1").startTable();
                way.accept(sheet);
                return sheet.workbook();
            }).toList();
            List<String> expected = written(workbooks.get(0));
            assertThat(written(workbooks.get(1))).as("%s", type).isEqualTo(expected);
            assertThat(written(workbooks.get(1))).as("the next workbook, %s", type).isEqualTo(expected);
        }
    }

    private static void number(RowGenerator row, Integer number) {
        row.nextCell().withDateFormat().havingValue(LocalDate.of(2026, 3, number)).nextCell().withCurrencyFormat()
            .withFormula(timesA(row, 2));
    }

    private static String timesA(RowGenerator row, int factor) {
        return (row.getWorkbookType() == WorkbookType.EXCEL_BIN ? "A" + (row.rowNum() + 1) : "[@a]") + "*" + factor;
    }

    @Test
    void canHaveNormalRowsAboveTheStreamedOnes() {
        TableConfiguration table = named("Items").withTotals(TableTotals.NONE.with("a", TotalsRowFunction.MAX).with("b", TotalsRowFunction.SUM));
        for (List<Integer> items : List.of(List.of(2, 3), List.<Integer>of())) {
            assertSame(sheet -> {
                number(sheet.nextRow(), 1);
                items.forEach(item -> number(sheet.nextRow(), item));
                sheet.endTable(table);
            }, sheet -> {
                number(sheet.nextRow(), 1);
                sheet.streamRows(items, StreamedRowsTableTest::number).endTable(table);
            });
        }
    }

    @Test
    void givesATotalTheFormatOfTheFirstRowIfItsColumnHasNoValues() {
        TableConfiguration table = named("Items").withTotals(TableTotals.NONE.with("a", TotalsRowFunction.SUM).with("b", TotalsRowFunction.SUM));
        BiConsumer<RowGenerator, Integer> writeRow = (row, item) -> {
            if (item == 1) {
                row.nextCell().withCurrencyFormat().nextCell();
            } else {
                row.nextCell().withDateFormat().nextCell().withDateFormat();
            }
        };
        for (List<Integer> items : List.of(List.of(1), List.of(1, 2), List.of(2, 1), List.of(2))) {
            assertSame(sheet -> {
                items.forEach(item -> writeRow.accept(sheet.nextRow(), item));
                sheet.endTable(table);
            }, sheet -> sheet.streamRows(items, writeRow).endTable(table));
            // The first row is a normal one.
            assertSame(sheet -> {
                sheet.nextRow().nextCell().withNumberFormat("0.0%").nextCell();
                items.forEach(item -> writeRow.accept(sheet.nextRow(), item));
                sheet.endTable(table);
            }, sheet -> {
                sheet.nextRow().nextCell().withNumberFormat("0.0%").nextCell();
                sheet.streamRows(items, writeRow).endTable(table);
            });
        }
    }

    @Test
    void givesATotalTheFormatOfTheLastValueInItsColumn() {
        TableConfiguration table = named("Items").withTotals(TableTotals.NONE.with("a", TotalsRowFunction.SUM).with("b", TotalsRowFunction.SUM));
        BiConsumer<RowGenerator, Integer> writeRow = (row, item) -> {
            if (item == 1) {
                row.nextCell().withNumberFormat("0.0%").havingValue(item);
            } else {
                row.cell(0).withCurrencyFormat();
            }
            row.cell(1);
        };
        List<Integer> items = IntStream.rangeClosed(1, 200).boxed().toList();
        assertSame(sheet -> {
            sheet.nextRow().cell(1).withDateFormat().havingValue(7);
            items.forEach(item -> writeRow.accept(sheet.nextRow(), item));
            sheet.endTable(table);
        }, sheet -> {
            sheet.nextRow().cell(1).withDateFormat().havingValue(7);
            sheet.streamRows(items, writeRow).endTable(table);
        });
    }

    @Test
    void knowsAColumnWhoseRowsDoNotAllHaveTheSameFormula() {
        BiConsumer<RowGenerator, Integer> writeRow = (row, item) -> row.nextCell().havingValue(item)
            .nextCell().withFormula(timesA(row, item == 150 ? 3 : 2));
        List<Integer> items = IntStream.rangeClosed(1, 200).boxed().toList();
        assertSame(sheet -> {
            items.forEach(item -> writeRow.accept(sheet.nextRow(), item));
            sheet.endTable(named("Items"));
        }, sheet -> sheet.streamRows(items, writeRow).endTable(named("Items")));
    }

    @Test
    void canEndAtTheColumnOfACell() {
        List<UnaryOperator<CellGenerator>> ends = List.of(cell -> cell, CellGenerator::nextCell);
        for (int i = 0; i < ends.size(); i++) {
            SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
            CellGenerator start = sheet.cell("B2").havingValue("a").startTable();
            sheet.cell("C2").havingValue("b");
            sheet.streamRows(List.of(1), (row, item) -> row.cell(1).havingValue(item));
            ends.get(i).apply(sheet.cell("B2")).endTable(named("Items"));

            assertThat(start.sheet()).isSameAs(sheet);
            assertThat(tableRanges(sheet)).containsExactly(i == 0 ? "B2:B3" : "B2:C3");
        }
    }

    @Test
    void hasItsHeaderInTheRowOfACellAboveTheStart() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A1").havingValue("a").nextCell().havingValue("b");
        sheet.cell("A2").havingValue("first").startTable();
        sheet.streamRows(List.of(1), (row, item) -> row.nextCell().havingValue(item));
        sheet.cell("B1").endTable(named("Items"));

        assertThat(tableRanges(sheet)).containsExactly("A1:B3");
    }

    @Test
    void hasAllHeadersWhateverTheCurrentCellIs() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().generateCells(List.of("a", "b", "c"), CellGenerator::havingValue);
        sheet.nextRow().nextCell().havingValue(1);
        sheet.streamRows(List.of(1), (row, item) -> row.nextCell().havingValue(item));
        CellGenerator last = sheet.cell("A1").row().endTable(named("Items"));

        assertThat(last.columnNum()).isEqualTo(2);
        assertThat(tableRanges(sheet)).containsExactly("A1:C3");
    }

    private static List<String> tableRanges(SheetGenerator sheet) {
        return ((XSSFSheet) saveAndReopen(sheet.createWorkbook()).getSheet("Data")).getTables().stream().map(table -> table.getCTTable().getRef()).toList();
    }

    @Test
    void canBeBesideAndBelowOtherTables() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A1").startTable().havingValue("above").cell("A2").endTable(named("Above"));
        sheet.cell("D1").startTable().havingValue("beside").cell("D4").endTable(named("Beside"));
        sheet.cell("A4").startTable().havingValue("streamed");
        sheet.streamRows(List.of(1, 2), (row, item) -> row.nextCell().withFormula("ROWS(Above)+ROWS(Beside)+ROWS(Streamed)")).endTable(named("Streamed"));
        sheet.cell("F1").startTable().havingValue("later").cell("F3").endTable(named("Later"));

        assertThat(tableRanges(sheet)).containsExactly("A1:A2", "D1:D4", "A4:A6", "F1:F3");
    }

    @Test
    void isRefusedIfItOverlapsAnother() {
        SheetGenerator sheet = streamed(named("Streamed"));
        sheet.cell("B1").startTable().cell("B2").endTable(named("Other"));

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
            .withMessage("The table B1:B2 on sheet 'Data' overlaps the table A1:B5");
    }

    /** Headers in row 1, a blank row 2, and two items from row 4 on, because there is a cell in row 3. */
    private static SheetGenerator streamed(TableConfiguration table) {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().generateCells(List.of("a", "b"), CellGenerator::havingValue);
        sheet.cell("H3").havingValue("beside");
        sheet.streamRows(List.of(1, 2), StreamedRowsTableTest::number).endTable(table);
        return sheet;
    }

    @Test
    void cannotHaveATableBesideItsStreamedRows() {
        SheetGenerator sheet = streamed(named("Streamed"));

        assertThatIllegalStateException().isThrownBy(() -> sheet.cell("H4")).withMessageContaining("the rows from 4 on belong to streamRows");
        CellGenerator last = sheet.cell("H1").startTable().cell("H3");
        assertThatIllegalStateException().isThrownBy(() -> last.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled("Total")))
            .withMessage("Row 4 of sheet 'Data' cannot be written, because the rows from 4 on belong to streamRows, which must come last on its sheet");
    }

    @Test
    void mustBeEnded() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().havingValue("a");
        sheet.streamRows(List.of(1), (row, item) -> row.nextCell().havingValue(item));

        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook)
            .withMessage("The table on sheet 'Data' is still open: call endTable before createWorkbook");
        assertThatIllegalStateException().isThrownBy(sheet::startTable).withMessageStartingWith("A table is already open");
        assertThatIllegalStateException().isThrownBy(sheet::nextRow).withMessageContaining("must come last");

        sheet.endTable(named("Items"));
        assertThat(tableRanges(sheet)).containsExactly("A1:A2");
        assertThatIllegalStateException().isThrownBy(sheet::nextRow).withMessageContaining("must come last");
    }

    @Test
    void canBeEndedAfterAFailure() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().havingValue("a");
        sheet.streamRows(List.of(1), (row, item) -> row.nextCell().havingValue(item));

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(named("no name")));
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(named("Items").withTotals(TableTotals.labeled("x".repeat(40_000)))));
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(named("Items").withTotals(TableTotals.NONE.with("b", TotalsRowFunction.SUM))));
        sheet.endTable(named("Items"));

        assertThat(tableRanges(sheet)).containsExactly("A1:A2");
    }

    @Test
    void isNotTheTableOfAnotherSheet() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Other").startTable().havingValue("a");

        assertThatIllegalStateException().isThrownBy(() -> workbook.sheet("Data").streamRows(List.of(1), (row, item) -> row.nextCell()))
            .withMessage("The table on sheet 'Other' is still open: call endTable before streamRows on sheet 'Data'");
    }

    @Test
    void doesNotContainStreamedRowsThatWereThereBefore() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.nextRow().generateCells(List.of("a", "b"), CellGenerator::havingValue);
        sheet.nextRow().generateCells(List.of(1, 2), CellGenerator::havingValue);
        sheet.streamRows(List.of(1), (row, item) -> row.nextCell().havingValue(item));
        sheet.cell("A1").startTable().cell("B2").endTable(named("Items"));

        assertThat(tableRanges(sheet)).containsExactly("A1:B2");
    }

    @GeneratedParametersTest
    void leavesRoomForTheTotals(WorkbookType type, boolean withTotals) {
        int lastRow = (type == WorkbookType.EXCEL_BIN ? SpreadsheetVersion.EXCEL97 : SpreadsheetVersion.EXCEL2007).getLastRowIndex();
        TableConfiguration table = withTotals ? named("Items").withTotals(TableTotals.NONE.with("a", TotalsRowFunction.COUNT)) : named("Items");
        for (int items = 2; items <= 4; items++) {
            SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withStartRow(lastRow - 3);
            sheet.startTable().havingValue("a");
            sheet.streamRows(Collections.nCopies(items, 1), (row, item) -> row.nextCell().havingValue(item)).endTable(table);
            if (items + (withTotals ? 1 : 0) <= 3) {
                Workbook workbook = saveAndReopen(sheet.createWorkbook());
                Cell last = workbook.getSheet("Data").getRow(lastRow - 3 + items + (withTotals ? 1 : 0)).getCell(0);
                assertThat(last.getNumericCellValue()).isEqualTo(withTotals ? items : 1);
            } else {
                assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
                    .withMessage("streamRows has more items than fit on sheet 'Data', which ends at row " + (lastRow + 1)
                        + (withTotals ? " and needs that one for the totals" : ""));
            }
        }
    }

    @GeneratedParametersTest
    void needsRoomForABlankRow(WorkbookType type, boolean withTotals) {
        int lastRow = (type == WorkbookType.EXCEL_BIN ? SpreadsheetVersion.EXCEL97 : SpreadsheetVersion.EXCEL2007).getLastRowIndex();
        int rowsBelow = withTotals ? 1 : 0;
        TableConfiguration table = withTotals ? named("Items").withTotals(TableTotals.labeled("Total")) : named("Items");
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withStartRow(lastRow - rowsBelow);
        sheet.startTable().havingValue("a");
        sheet.streamRows(List.of(), (row, item) -> row.nextCell());
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(table)).withMessageContaining("but row " + (lastRow + 1) + " is the last one");

        SheetGenerator higher = WorkbookGenerator.createSheet(type, "Data").withStartRow(lastRow - rowsBelow - 1);
        higher.startTable().havingValue("a");
        higher.streamRows(List.of(), (row, item) -> row.nextCell()).endTable(table);
        assertThat(saveAndReopen(higher.createWorkbook()).getSheet("Data").getLastRowNum()).isEqualTo(lastRow);
    }

    @Test
    void cannotContainMergedCells() {
        for (boolean withValue : new boolean[]{true, false}) {
            SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
            sheet.startTable().generateCells(List.of("a", "b"), CellGenerator::havingValue);
            sheet.streamRows(List.of(1, 2), (row, item) -> {
                row.cell(0).havingValue(item).mergeWithNextXCells(item - 1);
                if (withValue) {
                    row.cell(1).havingValue(item);
                }
            }).endTable(named("Items"));

            assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
                .withMessage("The table A1:B3 on sheet 'Data' cannot contain the merged cells A3:B3");
        }
    }

    @Test
    void refusesReferencesToItsOwnRowInTheTotalsAndBesideTheHeader() {
        SheetGenerator totals = WorkbookGenerator.createSheet("Data");
        totals.startTable().havingValue("a");
        totals.streamRows(List.of(1), (row, item) -> row.nextCell().havingValue(item))
            .endTable(named("Items").withTotals(TableTotals.NONE.withFormula("a", "Items[@a]")));
        assertThatIllegalArgumentException().isThrownBy(totals::createWorkbook).withMessageContaining("in cell A3 on sheet 'Data' refers to its own row of Items");

        SheetGenerator beside = streamed(named("Items"));
        beside.cell("H1").withFormula("Items[@a]");
        assertThatIllegalArgumentException().isThrownBy(beside::createWorkbook).withMessageContaining("refers to its own row of Items");
    }

    @Test
    void refusesHeadersThatExcelRefuses() {
        SheetGenerator sheet = streamed(named("Items"));
        sheet.cell("B1").havingValue("A");

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
            .withMessage("The table A1:B5 on sheet 'Data' has two columns with the same header, ignoring case: B1 is 'A'");
    }
}
