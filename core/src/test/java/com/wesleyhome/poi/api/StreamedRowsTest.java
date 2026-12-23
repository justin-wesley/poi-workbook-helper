package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.ReportGenerator;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.util.DefaultTempFileCreationStrategy;
import org.apache.poi.util.TempFile;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.lang.ref.WeakReference;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.concurrent.Callable;
import java.util.concurrent.CyclicBarrier;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicBoolean;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Supplier;
import java.util.stream.IntStream;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;
import static org.assertj.core.api.Assertions.assertThatNullPointerException;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.junit.jupiter.params.provider.Arguments.arguments;

/** Rows that are generated only while the workbook is written. */
class StreamedRowsTest {
    private static final List<String> NAMES = List.of("Ann", "Bo");

    record Order(String name, int amount) {
    }

    private static void writeName(RowGenerator row, String name) {
        row.nextCell().havingValue(name);
    }

    private static Sheet reopen(SheetGenerator sheet) {
        return saveAndReopen(sheet.createWorkbook()).getSheet("Data");
    }

    /** What Excel shows in each cell that is not blank, or its formula. */
    private static List<String> contents(Sheet sheet) {
        DataFormatter formatter = new DataFormatter(Locale.US);
        List<String> contents = new ArrayList<>();
        for (Row row : sheet) {
            for (Cell cell : row) {
                String text = cell.getCellType() == CellType.FORMULA ? cell.getCellFormula() : formatter.formatCellValue(cell);
                if (!text.isEmpty()) {
                    contents.add(cell.getAddress() + "=" + text);
                }
            }
        }
        return contents;
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void goBelowTheOthersInEachWorkbook(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data");
        sheet.cell("A2").havingValue("Name");
        AtomicInteger calls = new AtomicInteger();
        assertThat(sheet.streamRows(NAMES, (row, name) -> {
            calls.incrementAndGet();
            writeName(row, name);
        })).isSameAs(sheet);
        assertThat(calls).hasValue(0);

        assertThat(contents(reopen(sheet))).containsExactly("A2=Name", "A3=Ann", "A4=Bo");
        sheet.cell("B2").havingValue("later");
        assertThat(contents(reopen(sheet))).containsExactly("A2=Name", "B2=later", "A3=Ann", "A4=Bo");
        assertThat(calls).hasValue(4);
    }

    @Test
    void startAtTheStartRowOfASheetWithoutOthers() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").withStartRow(3).streamRows(NAMES, StreamedRowsTest::writeName);

        assertThat(contents(reopen(sheet))).containsExactly("A4=Ann", "A5=Bo");
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withStartRow(1));
    }

    @Test
    void canBeNone() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRows(List.<String>of(), StreamedRowsTest::writeName);

        assertThat(contents(reopen(sheet))).isEmpty();
        assertThat(contents(reopen(sheet))).isEmpty();
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void followTheSameRulesAsOthers(WorkbookType type) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        SheetGenerator sheet = workbook.sheet("Data");
        sheet.streamRows(List.of(3, 4), (row, number) -> row.withStartColumn(1).height(30)
            .nextCell().havingValue(LocalDate.of(2026, 1, number))
            .nextCell().usingStyle("big").havingValue(number)
            .nextCell().withFormula("C%d*Rates!A1", row.rowNum() + 1)
            .nextCell().havingValue("wide").mergeWithNextXCells(1).cellWidth(20)
            .nextCell().havingValue(new Link("https://example.com", "link")).hide());
        // Neither the style nor the other sheet has to be there before.
        workbook.sheet("Rates").nextCell().havingValue(2);
        workbook.generateStyles(styles -> styles.withNumberFormat("0.00").as("big"));

        Sheet written = reopen(sheet);

        assertThat(contents(written)).containsExactly("B1=1/3/26", "C1=3.00", "D1=C1*Rates!A1", "E1=wide", "G1=link",
            "B2=1/4/26", "C2=4.00", "D2=C2*Rates!A1", "E2=wide", "G2=link");
        assertThat(written.getWorkbook().getCreationHelper().createFormulaEvaluator().evaluate(written.getRow(1).getCell(3)).getNumberValue()).isEqualTo(8);
        assertThat(written.getMergedRegions()).extracting(region -> region.formatAsString()).containsExactly("E1:F1", "E2:F2");
        assertThat(written.getRow(1).getHeightInPoints()).isEqualTo(30);
        assertThat(written.getColumnWidth(4)).isEqualTo(20 * 256);
        assertThat(written.isColumnHidden(6)).isTrue();
        assertThat(written.getRow(1).getCell(6).getHyperlink().getAddress()).isEqualTo("https://example.com");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void cannotHideAValueUnderMergedCells(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").streamRows(NAMES, (row, name) -> {
            row.cell(0).mergeWithNextXCells(1);
            row.cell(1).havingValue(name);
        });

        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook).withMessageStartingWith("The value in B1 on sheet 'Data' would be hidden");
    }

    @Test
    void canReferToATableAbove() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A1").havingValue("Amount").startTable().cell("A2").havingValue(5)
            .endTable(new DefaultTableConfiguration(TableStyle.NONE, TableTotals.labeled("Total")).withName("Sales"));
        sheet.streamRows(NAMES, (row, name) -> row.nextCell().withFormula("SUM(Sales[Amount])"));

        assertThat(contents(reopen(sheet))).containsExactly("A1=Amount", "A2=5", "A3=Total", "A4=SUM(Sales[Amount])", "A5=SUM(Sales[Amount])");
    }

    @Test
    void canComeAfterAReport() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        ReportGenerator.into(workbook).applyReport(List.of(new Order("Pen", 3)), Order.class);
        SheetGenerator sheet = workbook.sheet("Order").streamRows(NAMES, StreamedRowsTest::writeName);

        assertThat(contents(saveAndReopen(sheet.createWorkbook()).getSheet("Order"))).contains("A4=Pen", "A5=Ann", "A6=Bo");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void countForTheWidthOfColumns(WorkbookType type) {
        String longText = "a text that is much longer than its header";
        for (boolean all : new boolean[]{true, false}) {
            List<Consumer<SheetGenerator>> ways = List.of(
                sheet -> sheet.nextRow().nextCell().havingValue(longText).nextCell().cellWidth(3).havingValue(longText).nextCell().havingValue(longText),
                sheet -> sheet.streamRows(List.of(longText), (row, text) -> row
                    .nextCell().autosize().havingValue(text).nextCell().cellWidth(3).havingValue(text).nextCell().havingValue(text)));
            List<List<Integer>> widths = ways.stream().map(way -> {
                SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data");
                sheet.nextRow().nextCell().havingValue("Name");
                if (all) {
                    sheet.autosize();
                } else {
                    sheet.autosize(0);
                }
                way.accept(sheet);
                Sheet written = reopen(sheet);
                return IntStream.range(0, 4).mapToObj(written::getColumnWidth).toList();
            }).toList();

            assertThat(widths.get(1)).isEqualTo(widths.get(0));
            assertThat(widths.get(1).get(0)).isGreaterThan(30 * 256);
            assertThat(widths.get(1).get(1)).isEqualTo(3 * 256);
            assertThat(widths.get(1).get(2) > 30 * 256).isEqualTo(all);
        }
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void canAutosizeAColumnThatHasAWidth(WorkbookType type) {
        String longText = "a text that is much longer than its header";
        List<BiConsumer<RowGenerator, String>> writers = List.of(
            (row, text) -> row.nextCell().cellWidth(3).autosize().havingValue(text),
            (row, text) -> row.nextCell().autosize().cellWidth(3).havingValue(text),
            // Only the short text after the long one asks for it.
            (row, text) -> {
                CellGenerator cell = row.nextCell().cellWidth(3).havingValue(text);
                if (!text.equals(longText)) {
                    cell.autosize();
                }
            });
        for (BiConsumer<RowGenerator, String> writer : writers) {
            for (List<String> texts : List.of(List.of(longText, "x"), List.of("x"))) {
                for (String above : List.of("h", longText)) {
                    SheetGenerator normal = WorkbookGenerator.createSheet(type, "Data").autosize();
                    normal.nextRow().nextCell().cellWidth(4).havingValue(above);
                    texts.forEach(text -> writer.accept(normal.nextRow(), text));

                    AtomicBoolean autosized = new AtomicBoolean(true);
                    SheetGenerator streamed = WorkbookGenerator.createSheet(type, "Data").autosize();
                    streamed.nextRow().nextCell().cellWidth(4).havingValue(above);
                    streamed.streamRows(texts, (row, text) -> {
                        if (autosized.get()) {
                            writer.accept(row, text);
                        } else {
                            row.nextCell().cellWidth(3).havingValue(text);
                        }
                    });

                    int expected = reopen(normal).getColumnWidth(0);
                    assertThat(reopen(streamed).getColumnWidth(0)).isEqualTo(expected).isNotEqualTo(3 * 256);
                    assertThat(reopen(streamed).getColumnWidth(0)).isEqualTo(expected);
                    autosized.set(false);
                    assertThat(reopen(streamed).getColumnWidth(0)).isEqualTo(3 * 256);
                }
            }
        }
    }

    @Test
    void cannotBeWrittenByTheTextOfAValue() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.nextRow().nextCell().havingValue(new Object() {
            @Override
            public String toString() {
                return "rows: " + sheet.row(0).rowNum();
            }
        });

        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook)
            .withMessage("Nothing can change the workbook while it is being created, so this cannot go to row 1 of sheet 'Data'");
    }

    static Stream<Arguments> waysOutOfTheRow() {
        return Stream.of(
            arguments("add another row", (Consumer<RowGenerator>) RowGenerator::nextRow),
            arguments("add another row", (Consumer<RowGenerator>) row -> row.nextCell().nextRow()),
            arguments("add another row", (Consumer<RowGenerator>) row -> row.generateRows(NAMES, (r, name) -> r)),
            arguments("go to row 1 of sheet 'Data'", (Consumer<RowGenerator>) row -> row.row(0)),
            arguments("go to row 4 of sheet 'Data'", (Consumer<RowGenerator>) row -> row.cell("A4")),
            arguments("go to row 2 of sheet 'Other'", (Consumer<RowGenerator>) row -> otherSheet(row).row(1)),
            arguments("go to the sheet 'Third'", (Consumer<RowGenerator>) row -> row.sheet("Third")),
            arguments("start a table", (Consumer<RowGenerator>) RowGenerator::startTable),
            arguments("create another workbook", (Consumer<RowGenerator>) RowGenerator::createWorkbook),
            arguments("define the style 'BOLD'", (Consumer<RowGenerator>) row -> row.workbook().cellStyler().withItalicFont().as("BOLD")),
            arguments("define the style 'new'", (Consumer<RowGenerator>) row -> row.nextCell().withItalicFont().as("new")),
            arguments("write a report", (Consumer<RowGenerator>) row -> ReportGenerator.into(row.workbook()).applyReport(List.of(new Order("Pen", 3)), Order.class)),
            arguments("stream other rows", (Consumer<RowGenerator>) row -> otherSheet(row).streamRows(NAMES, StreamedRowsTest::writeName)),
            arguments("rename a sheet", (Consumer<RowGenerator>) row -> row.sheet().withSheetName("New")),
            arguments("autosize a column", (Consumer<RowGenerator>) row -> row.cell(7).autosize()),
            arguments("autosize a column", (Consumer<RowGenerator>) row -> row.sheet().autosize()),
            arguments("add banding", (Consumer<RowGenerator>) row -> row.sheet().withBanding("A1:B2", Banding.rows(RgbColor.of("#1F4E79")))),
            arguments("add a validation", (Consumer<RowGenerator>) row -> row.sheet().withValidation("A1", Validation.list("a"))),
            arguments("change the print setup", (Consumer<RowGenerator>) row -> row.sheet().withPrintSetup(PrintSetup.landscape())),
            arguments("freeze rows", (Consumer<RowGenerator>) row -> row.sheet().withFrozenRows(1)),
            arguments("freeze columns", (Consumer<RowGenerator>) row -> row.sheet().withFrozenColumns(1)),
            arguments("hide a column of sheet 'Other'", (Consumer<RowGenerator>) row -> otherSheet(row).hide(1)));
    }

    /** The current sheet of the workbook. */
    private static SheetGenerator otherSheet(RowGenerator row) {
        return row.workbook().sheet();
    }

    @ParameterizedTest
    @MethodSource("waysOutOfTheRow")
    void cannotLeaveTheirRow(String what, Consumer<RowGenerator> wayOut) {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A2").havingValue("above");
        AtomicInteger calls = new AtomicInteger();
        sheet.streamRows(NAMES, (row, name) -> {
            calls.incrementAndGet();
            wayOut.accept(row);
        });
        sheet.sheet("Other").nextCell().havingValue("other");

        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook)
            .withMessageStartingWith("The function of streamRows can only write its own row, which is row 3 of sheet 'Data'. It cannot " + what);
        assertThat(calls).hasValue(1);
        // The generator can still be used.
        assertThat(sheet.sheet("Other").nextRow().rowNum()).isEqualTo(1);
    }

    static Stream<Arguments> changesOfTheWorkbook() {
        return Stream.of(
            arguments("change row 1 of sheet 'Data'", null),
            arguments("go to row 1 of sheet 'Data'", (Consumer<SheetGenerator>) sheet -> sheet.cell("B1").havingValue("total")),
            arguments("go to row 1 of sheet 'First'", (Consumer<SheetGenerator>) sheet -> sheet.workbook().sheet().row(0)),
            arguments("add another row", (Consumer<SheetGenerator>) SheetGenerator::nextRow),
            arguments("go to the sheet 'New'", (Consumer<SheetGenerator>) sheet -> sheet.sheet("New")),
            arguments("rename a sheet", (Consumer<SheetGenerator>) sheet -> sheet.withSheetName("New")),
            arguments("write a report", (Consumer<SheetGenerator>) sheet -> ReportGenerator.into(sheet.workbook()).applyReport(List.of(new Order("Pen", 3)), Order.class)),
            arguments("define the style 'st'", (Consumer<SheetGenerator>) sheet -> sheet.workbook().cellStyler().withItalicFont().as("st")),
            arguments("autosize a column", (Consumer<SheetGenerator>) SheetGenerator::autosize),
            arguments("autosize a column", (Consumer<SheetGenerator>) sheet -> sheet.autosize(1)),
            arguments("hide a column of sheet 'Data'", (Consumer<SheetGenerator>) sheet -> sheet.hide(1)),
            arguments("change the start row", (Consumer<SheetGenerator>) sheet -> sheet.withStartRow(1)),
            arguments("create another workbook", (Consumer<SheetGenerator>) SheetGenerator::createWorkbook));
    }

    /** Sources of two items that run the action at a certain moment. */
    private static Map<String, Consumer<SheetGenerator>> sourcesThatRun(Runnable action) {
        Iterator<String> names = NAMES.iterator();
        Iterator<String> changingInHasNext = new Iterator<>() {
            @Override
            public boolean hasNext() {
                action.run();
                return names.hasNext();
            }

            @Override
            public String next() {
                return names.next();
            }
        };
        return Map.of(
            "iterator()", sheet -> sheet.streamRows(() -> {
                action.run();
                return NAMES.iterator();
            }, StreamedRowsTest::writeName),
            "hasNext()", sheet -> sheet.streamRows(() -> changingInHasNext, StreamedRowsTest::writeName),
            "supplier", sheet -> sheet.streamRowsFrom(() -> {
                action.run();
                return NAMES.stream();
            }, StreamedRowsTest::writeName),
            "stage", sheet -> sheet.streamRowsFrom(() -> NAMES.stream().peek(name -> action.run()), StreamedRowsTest::writeName),
            "onClose", sheet -> sheet.streamRowsFrom(() -> NAMES.stream().onClose(action), StreamedRowsTest::writeName));
    }

    @ParameterizedTest
    @MethodSource("changesOfTheWorkbook")
    void cannotChangeTheWorkbookWithTheirSource(String what, Consumer<SheetGenerator> change) {
        for (String moment : List.of("iterator()", "hasNext()", "supplier", "stage", "onClose")) {
            WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
            SheetGenerator sheet = workbook.sheet("Data");
            boolean changesACell = what.startsWith("change row");
            CellGenerator above = changesACell ? sheet.cell("A1") : null;
            sourcesThatRun(() -> {
                if (changesACell) {
                    above.havingValue("total");
                } else {
                    change.accept(sheet);
                }
            }).get(moment).accept(sheet);
            workbook.sheet("First").nextCell().havingValue("first");

            assertThatIllegalStateException().as(moment).isThrownBy(sheet::createWorkbook)
                .withMessageStartingWith("Nothing can change the workbook while it is being created, so this cannot " + what);
            // The generator can still be used.
            assertThat(workbook.sheet("First").nextRow().rowNum()).isEqualTo(1);
        }
    }

    @Test
    void canChangeTheWorkbookOfAnotherGeneratorWithTheirSource() {
        SheetGenerator other = WorkbookGenerator.createSheet("Data");
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRowsFrom(() -> {
            other.nextRow().nextCell().havingValue("other");
            assertThat(contents(reopen(other))).isNotEmpty();
            return NAMES.stream();
        }, StreamedRowsTest::writeName);

        assertThat(contents(reopen(sheet))).containsExactly("A1=Ann", "A2=Bo");
        assertThat(contents(reopen(other))).containsExactly("A1=other");
    }

    @Test
    void canBeWrittenByTwoThreadsAtTheSameTime() throws Exception {
        CyclicBarrier bothAreWriting = new CyclicBarrier(2);
        Callable<List<String>> write = () -> {
            SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRows(NAMES, (row, name) -> {
                try {
                    bothAreWriting.await(30, TimeUnit.SECONDS);
                } catch (Exception e) {
                    throw new IllegalStateException(e);
                }
                writeName(row, name);
            });
            return contents(reopen(sheet));
        };
        ExecutorService executor = Executors.newFixedThreadPool(2);
        try {
            for (Future<List<String>> written : executor.invokeAll(List.of(write, write))) {
                assertThat(written.get()).containsExactly("A1=Ann", "A2=Bo");
            }
        } finally {
            executor.shutdownNow();
        }
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leaveNothingBehindForTheNextWorkbook(WorkbookType type) {
        AtomicBoolean special = new AtomicBoolean(true);
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data");
        sheet.nextRow().nextCell().havingValue("Name");
        sheet.autosize().streamRows(NAMES, (row, name) -> {
            writeName(row, name);
            if (special.get()) {
                row.height(40).cell(1).hide();
                row.cell(2).cellWidth(50);
                row.cell(3).autosize().havingValue("a text that is much longer than the others");
                row.cell(4).withBoldFont().mergeWithNextXCells(1);
            }
        });
        SheetGenerator plain = WorkbookGenerator.createSheet(type, "Data");
        plain.nextRow().nextCell().havingValue("Name");
        plain.autosize().streamRows(NAMES, StreamedRowsTest::writeName);

        Sheet first = reopen(sheet);
        assertThat(first.isColumnHidden(1)).isTrue();
        special.set(false);
        Sheet second = reopen(sheet);

        Sheet expected = reopen(plain);
        for (int column = 0; column < 7; column++) {
            assertThat(second.isColumnHidden(column)).isFalse();
            assertThat(second.getColumnWidth(column)).isEqualTo(expected.getColumnWidth(column));
        }
        assertThat(second.getRow(1).getHeight()).isEqualTo(expected.getRow(1).getHeight());
        assertThat(second.getMergedRegions()).isEmpty();
        assertThat(contents(second)).containsExactly("A1=Name", "A2=Ann", "A3=Bo");
    }

    static Stream<Arguments> changesOfAnotherRow() {
        return Stream.of(
            arguments("value", (Consumer<CellGenerator>) cell -> cell.havingValue(1)),
            arguments("formula", (Consumer<CellGenerator>) cell -> cell.withFormula("1+1")),
            arguments("merged cells", (Consumer<CellGenerator>) cell -> cell.mergeWithNextXCells(1)),
            arguments("named style", (Consumer<CellGenerator>) cell -> cell.usingStyle("BOLD")),
            arguments("own style", (Consumer<CellGenerator>) CellGenerator::withBoldFont),
            arguments("format", (Consumer<CellGenerator>) CellGenerator::withDateFormat),
            arguments("no style", (Consumer<CellGenerator>) CellGenerator::withoutOwnStyling),
            arguments("width", (Consumer<CellGenerator>) cell -> cell.cellWidth(3)),
            arguments("next cell", (Consumer<CellGenerator>) CellGenerator::nextCell),
            arguments("height", (Consumer<CellGenerator>) cell -> cell.row().height(3)),
            arguments("start column", (Consumer<CellGenerator>) cell -> cell.row().withStartColumn(3)));
    }

    @ParameterizedTest(name = "{0}")
    @MethodSource("changesOfAnotherRow")
    void cannotChangeARowThatIsWritten(String change, Consumer<CellGenerator> changeOf) {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        CellGenerator above = sheet.cell("A1");
        sheet.streamRows(NAMES, (row, name) -> changeOf.accept(above));
        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook)
            .withMessage("The function of streamRows can only write its own row, which is row 2 of sheet 'Data'. It cannot change row 1 of sheet 'Data'");

        List<CellGenerator> kept = new ArrayList<>();
        SheetGenerator other = WorkbookGenerator.createSheet("Data").streamRows(NAMES, (row, name) -> kept.add(row.nextCell()));
        reopen(other);
        assertThatIllegalStateException().isThrownBy(() -> changeOf.accept(kept.get(1)))
            .withMessage("Row 2 of sheet 'Data' is written already. It can only be changed inside the function of streamRows");
    }

    @Test
    void canReachTheirOwnRowInEveryWay() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A2").havingValue("above");
        sheet.streamRows(List.of("own"), (row, name) -> {
            row.cell("A3").havingValue(name);
            row.row(2).cell(1).havingValue(name);
            row.sheet().row().cell(2).havingValue(name);
            row.nextCell().row().row().nextCell().havingValue(row.sheet().rowNum());
        });

        assertThat(contents(reopen(sheet))).containsExactly("A2=above", "A3=own", "B3=own", "C3=own", "E3=2");
        assertThat(sheet.rowNum()).isEqualTo(1);
    }

    @Test
    void mustComeLastOnTheirSheet() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A2").havingValue("above").startTable();
        assertThatIllegalStateException().isThrownBy(() -> sheet.streamRows(NAMES, StreamedRowsTest::writeName))
            .withMessage("The table on sheet 'Data' is still open: call endTable before streamRows");
        sheet.cell("A3").havingValue(1).endTable(TableStyle.NONE);
        sheet.streamRows(NAMES, StreamedRowsTest::writeName);

        String problem = "of sheet 'Data' cannot be written, because the rows from 4 on belong to streamRows, which must come last on its sheet";
        assertThatIllegalStateException().isThrownBy(sheet::nextRow).withMessage("Row 4 " + problem);
        assertThatIllegalStateException().isThrownBy(() -> sheet.cell("B4")).withMessage("Row 4 " + problem);
        assertThatIllegalStateException().isThrownBy(() -> sheet.row(9)).withMessage("Row 10 " + problem);
        assertThatIllegalStateException().isThrownBy(() -> sheet.streamRows(NAMES, StreamedRowsTest::writeName))
            .withMessageContaining("'Data' has streamed rows already");
        assertThat(sheet.cell("C1").havingValue("free").rowNum()).isZero();
        // Another sheet can have its own.
        sheet.sheet("Other").streamRows(NAMES, StreamedRowsTest::writeName);
        assertThat(saveAndReopen(sheet.createWorkbook()).getSheet("Other").getLastRowNum()).isEqualTo(1);
    }

    @Test
    void cannotHaveATotalsRowAmongThem() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.cell("A1").havingValue("Name").cell("A2").havingValue("Ann");
        sheet.streamRows(NAMES, StreamedRowsTest::writeName);
        CellGenerator end = sheet.cell("A1").startTable().cell("A2");

        assertThatIllegalStateException().isThrownBy(() -> end.endTable(TableStyle.NONE, TableTotals.labeled("Total")))
            .withMessageStartingWith("Row 3 of sheet 'Data' cannot be written");
    }

    @Test
    void cannotHaveAReportBelow() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Order").streamRows(NAMES, StreamedRowsTest::writeName);
        Iterable<Order> unread = () -> {
            throw new AssertionError("The records were read");
        };

        assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook).applyReport(unread, Order.class))
            .withMessageStartingWith("Row 1 of sheet 'Order' cannot be written");
    }

    @Test
    void cannotBeMoreThanTheSheetHasRoomFor() {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Data").withStartRow(65_534);
        BiConsumer<RowGenerator, Integer> writeRow = (row, number) -> row.nextCell().havingValue(number);

        assertThat(contents(reopen(sheet.streamRows(List.of(1, 2), writeRow)))).containsExactly("A65535=1", "A65536=2");
        SheetGenerator tooMany = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Data").withStartRow(65_534)
            .streamRowsFrom(() -> Stream.iterate(1, i -> i + 1), writeRow);
        assertThatIllegalArgumentException().isThrownBy(tooMany::createWorkbook)
            .withMessage("streamRows has more items than fit on sheet 'Data', which ends at row 65536");
        assertThatIllegalArgumentException().isThrownBy(WorkbookGenerator.createSheet("Data").withStartRow(1_048_576).streamRows(List.of(1), writeRow)::createWorkbook)
            .withMessageEndingWith("ends at row 1048576");
    }

    @Test
    void cannotUseUpTheSameItemsTwice() {
        Iterator<String> names = NAMES.iterator();
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRows(() -> names, StreamedRowsTest::writeName);
        assertThat(contents(reopen(sheet))).hasSize(2);
        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook).withMessageStartingWith("The items of streamRows are used up already");

        Iterator<String> shared = NAMES.iterator();
        SheetGenerator twoSheets = WorkbookGenerator.createSheet("Data").streamRows(() -> shared, StreamedRowsTest::writeName);
        twoSheets.sheet("Other").streamRows(() -> shared, StreamedRowsTest::writeName);
        assertThatIllegalStateException().isThrownBy(twoSheets::createWorkbook).withMessageStartingWith("The items of streamRows are used up already");

        SheetGenerator ofStream = WorkbookGenerator.createSheet("Data").streamRows(NAMES.stream()::iterator, StreamedRowsTest::writeName);
        assertThat(contents(reopen(ofStream))).hasSize(2);
        assertThatIllegalStateException().isThrownBy(ofStream::createWorkbook);
    }

    /** Equal to every other one with the same name, and with another hash code after each item. */
    private static final class EqualIterator implements Iterator<String> {
        private int left = 2;

        @Override
        public boolean hasNext() {
            return left > 0;
        }

        @Override
        public String next() {
            return "item " + left--;
        }

        @Override
        public boolean equals(Object other) {
            return other instanceof EqualIterator;
        }

        @Override
        public int hashCode() {
            return left;
        }
    }

    @Test
    void areUsedUpOnlyIfTheyHaveTheSameIteratorAndNotAnEqualOne() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRows(EqualIterator::new, StreamedRowsTest::writeName);
        sheet.sheet("Other").streamRows(EqualIterator::new, StreamedRowsTest::writeName);
        assertThat(contents(reopen(sheet))).hasSize(2);
        assertThat(contents(reopen(sheet))).hasSize(2);

        EqualIterator same = new EqualIterator();
        SheetGenerator twice = WorkbookGenerator.createSheet("Data").streamRows(() -> same, StreamedRowsTest::writeName);
        reopen(twice);
        same.left = 1;
        assertThatIllegalStateException().isThrownBy(twice::createWorkbook).withMessageStartingWith("The items of streamRows are used up already");
    }

    @Test
    void doNotKeepUsedIteratorsInMemory() throws InterruptedException {
        List<WeakReference<Iterator<String>>> iterators = new ArrayList<>();
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRows(() -> {
            Iterator<String> names = new EqualIterator();
            iterators.add(new WeakReference<>(names));
            return names;
        }, StreamedRowsTest::writeName);
        reopen(sheet);

        for (int i = 0; i < 50 && iterators.get(0).get() != null; i++) {
            System.gc();
            Thread.sleep(20);
        }

        assertThat(iterators.get(0).get()).isNull();
        assertThat(contents(reopen(sheet))).hasSize(2);
    }

    @Test
    void canComeFromStreamsThatAreClosed() {
        List<String> closed = new ArrayList<>();
        Supplier<Stream<String>> streams = () -> NAMES.parallelStream().onClose(() -> closed.add("closed"));
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data").streamRowsFrom(streams, StreamedRowsTest::writeName);
        assertThat(closed).isEmpty();

        assertThat(contents(reopen(sheet))).containsExactly("A1=Ann", "A2=Bo");
        assertThat(contents(reopen(sheet))).containsExactly("A1=Ann", "A2=Bo");
        assertThat(closed).hasSize(2);
        assertThatNullPointerException().isThrownBy(WorkbookGenerator.createSheet().streamRowsFrom(() -> null, (row, item) -> { })::createWorkbook)
            .withMessage("The supplier of streamRowsFrom returned null");
    }

    @Test
    void takeLambdasAndMethodReferences() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.streamRowsFrom(NAMES::stream, (row, name) -> row.nextCell().havingValue(name.length()));
        sheet.sheet("2").streamRowsFrom(() -> NAMES.stream(), (row, name) -> row.nextCell().havingValue(name.length()));
        sheet.sheet("3").streamRows(NAMES::iterator, (row, name) -> row.nextCell().havingValue(name.length()));
        // An action for a supertype of the items.
        BiConsumer<RowGenerator, Object> writeAny = (row, value) -> row.nextCell().havingValue(value);
        sheet.sheet("4").streamRowsFrom(() -> NAMES.stream().filter(name -> !name.isEmpty()), writeAny);

        assertThat(contents(saveAndReopen(sheet.createWorkbook()).getSheet("4"))).containsExactly("A1=Ann", "A2=Bo");
    }

    @Test
    void needASourceAndAFunction() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        assertThatNullPointerException().isThrownBy(() -> sheet.streamRows(null, StreamedRowsTest::writeName)).withMessage("items");
        assertThatNullPointerException().isThrownBy(() -> sheet.streamRowsFrom(null, StreamedRowsTest::writeName)).withMessage("streams");
        assertThatNullPointerException().isThrownBy(() -> sheet.streamRows(NAMES, null)).withMessage("writeRow");
        assertThat(sheet.nextRow().rowNum()).isZero();
    }

    @ParameterizedTest
    @ValueSource(booleans = {true, false})
    void keepTheOldFileIfTheyFailHalfway(boolean itemsFail, @TempDir Path directory, @TempDir Path temporary) throws IOException {
        RuntimeException failure = new RuntimeException("connection lost");
        AtomicInteger closed = new AtomicInteger();
        // More than POI keeps in memory, so that a part is in a temporary file already.
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Data").streamRowsFrom(
            () -> IntStream.range(0, 1000).boxed().peek(i -> failAt(i, itemsFail ? 500 : -1, failure)).onClose(closed::incrementAndGet),
            (row, i) -> {
                failAt(i, itemsFail ? -1 : 500, failure);
                row.nextCell().havingValue(i);
                assertThat(temporary).isNotEmptyDirectory();
            });
        Path file = Files.writeString(directory.resolve("data.xlsx"), "old");

        TempFile.withStrategy(new DefaultTempFileCreationStrategy(temporary.toFile()), () -> {
            assertThatThrownBy(() -> sheet.writeTo(file)).isSameAs(failure);
            return null;
        });

        assertThat(closed).hasValue(1);
        assertThat(file).hasContent("old");
        assertThat(directory).isDirectoryNotContaining(path -> !path.equals(file));
        assertThat(temporary).isEmptyDirectory();
    }

    private static void failAt(int i, int failing, RuntimeException failure) {
        if (i == failing) {
            throw failure;
        }
    }

    @Test
    void leaveNothingBehindInTheGeneratorAfterAFailure() throws IOException {
        AtomicInteger failures = new AtomicInteger(1);
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.nextRow().nextCell().havingValue("Name");
        sheet.streamRows(NAMES, (row, name) -> {
            writeName(row, name);
            if (failures.getAndDecrement() > 0) {
                throw new IllegalArgumentException("once");
            }
        });

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessage("once");
        assertThat(sheet.rowNum()).isZero();
        try (Workbook workbook = sheet.createWorkbook()) {
            assertThat(contents(workbook.getSheet("Data"))).containsExactly("A1=Name", "A2=Ann", "A3=Bo");
        }
    }
}
