package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.SheetGenerator;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.WorkbookType;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.MethodSource;

import java.io.IOException;
import java.lang.reflect.UndeclaredThrowableException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;
import java.util.Locale;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Function;
import java.util.stream.IntStream;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.WorkbookDescription.describe;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;
import static org.assertj.core.api.Assertions.assertThatNullPointerException;
import static org.assertj.core.api.Assertions.catchThrowable;
import static org.junit.jupiter.params.provider.Arguments.arguments;

/** Reports whose records are read while the workbook is written. */
class StreamedReportTest {

    /** With gaps between the columns, links, a formatter, a formula for each record, a calculated column and totals. */
    @Report(sheetName = "Orders", title = "All orders", description = "With everything", freezeHeader = true, tableName = "Orders")
    @CalculatedColumn(header = "Amount", formula = "[@Quantity]*[@Price]", columnType = ColumnType.CURRENCY, totalFunction = TotalsRowFunction.SUM)
    record Order(@ReportColumn(columnIdentifier = "B") String product,
                 @ReportColumn(columnIdentifier = "D", columnHeader = "Quantity", totalFunction = TotalsRowFunction.MAX) Integer quantity,
                 @ReportColumn(columnHeader = "Price", numberFormat = "0.000", totalFunction = TotalsRowFunction.AVERAGE) double price,
                 @ReportColumn(totalFunction = TotalsRowFunction.MIN) LocalDate day,
                 @ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${this}") String link,
                 @ReportColumn(columnType = ColumnType.FORMULA) String formula) {
    }

    private static Order order(int i) {
        return new Order("Product " + i, i % 7 == 0 ? null : i, i * 1.5, LocalDate.of(2026, 1, 1).plusDays(i), "a b" + i, "1+" + i);
    }

    record Plain(String name, int count) {
    }

    /** Not a record. */
    @Report(sheetName = "Beans", title = "")
    static class Bean {
        @ReportColumn
        private final String text;

        Bean(String text) {
            this.text = text;
        }

        @ReportColumn
        public int getLength() {
            return text.length();
        }
    }

    enum Way {
        NORMAL {
            @Override
            <T> ReportGenerator apply(ReportGenerator reports, List<T> records, ReportConfiguration<T> configuration) {
                return reports.applyReport(records, configuration);
            }
        },
        RECORDS {
            @Override
            <T> ReportGenerator apply(ReportGenerator reports, List<T> records, ReportConfiguration<T> configuration) {
                return reports.applyStreamedReport(records, configuration);
            }
        },
        STREAM {
            @Override
            <T> ReportGenerator apply(ReportGenerator reports, List<T> records, ReportConfiguration<T> configuration) {
                return reports.applyStreamedReportFrom(records::stream, configuration);
            }
        };

        abstract <T> ReportGenerator apply(ReportGenerator reports, List<T> records, ReportConfiguration<T> configuration);

        <T> ReportGenerator apply(ReportGenerator reports, List<T> records, Class<T> reportClass) {
            return apply(reports, records, new AnnotatedReportConfiguration<>(reportClass));
        }
    }

    /** POI keeps 100 rows. */
    enum Count {
        NONE(0), ONE(1), MANY(250);

        private final int count;

        Count(int count) {
            this.count = count;
        }

        <T> List<T> of(Function<Integer, T> record) {
            return IntStream.rangeClosed(1, count).boxed().map(record).toList();
        }
    }

    private static List<String> written(ReportGenerator reports) {
        return describe(saveAndReopen(reports.createWorkbook()));
    }

    private static ReportGenerator reports(WorkbookType type, Way way, Count count) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        workbook.sheet("Summary").nextCell().withFormula("SUM(Orders[Amount])+Orders[[#Totals],[Quantity]]");
        ReportGenerator reports = ReportGenerator.into(workbook);
        way.apply(reports, count.of(StreamedReportTest::order), Order.class);
        reports.applyReport(List.of(new Plain("above", 1)), Plain.class);
        way.apply(reports, count.of(i -> new Plain("Name " + i, i)), Plain.class);
        way.apply(reports, count.of(i -> new Bean("Bean " + i)), Bean.class);
        workbook.sheet("Later").nextCell().withFormula("SUM(Orders[Amount])+COUNT(Table2[COUNT])");
        return reports;
    }

    @GeneratedParametersTest
    void isTheSameAsANormalOne(Count count, boolean streamedWorkbook) {
        WorkbookType type = streamedWorkbook ? WorkbookType.EXCEL_STREAM : WorkbookType.EXCEL_OPEN;
        List<String> expected = written(reports(type, Way.NORMAL, count));

        for (Way way : List.of(Way.RECORDS, Way.STREAM)) {
            ReportGenerator streamed = reports(type, way, count);
            assertThat(written(streamed)).isEqualTo(expected);
            assertThat(written(streamed)).as("the next workbook").isEqualTo(expected);
        }
    }

    @Test
    void canBeCreatedInOneCall() throws IOException {
        List<Plain> records = List.of(new Plain("a", 1), new Plain("b", 2));
        AnnotatedReportConfiguration<Plain> configuration = new AnnotatedReportConfiguration<>(Plain.class);
        List<String> expected = written(ReportGenerator.createReport(records, Plain.class));

        for (ReportGenerator reports : List.of(ReportGenerator.createStreamedReport(records, Plain.class), ReportGenerator.createStreamedReport(records, configuration),
            ReportGenerator.createStreamedReportFrom(records::stream, Plain.class), ReportGenerator.createStreamedReportFrom(records::stream, configuration),
            ReportGenerator.createNewWorkbook().applyStreamedReport(records, Plain.class),
            ReportGenerator.createNewWorkbook().applyStreamedReportFrom(records::stream, Plain.class))) {
            assertThat(written(reports)).isEqualTo(expected);
        }
        try (Workbook workbook = ReportGenerator.createStreamedReport(records, Plain.class).createWorkbook()) {
            assertThat(workbook).isInstanceOf(SXSSFWorkbook.class);
        }
    }

    @Test
    void readsTheRecordsOneAfterTheOtherForEachWorkbook() {
        List<String> events = new ArrayList<>();
        ReportGenerator reports = ReportGenerator.createStreamedReportFrom(
            () -> Stream.of(1, 2).map(i -> {
                events.add("read " + i);
                return new Plain("Name " + i, i);
            }).onClose(() -> events.add("closed")),
            writing(Plain.class, (cell, value) -> {
                if (value instanceof Integer) {
                    events.add("wrote " + value);
                }
            }));
        assertThat(events).isEmpty();

        List<String> expected = List.of("read 1", "wrote 1", "read 2", "wrote 2", "closed");
        written(reports);
        assertThat(events).isEqualTo(expected);
        written(reports);
        assertThat(events.subList(expected.size(), events.size())).isEqualTo(expected);
    }

    private static <T> ReportConfiguration<T> writing(Class<T> reportClass, BiConsumer<CellGenerator, Object> andThen) {
        return new AnnotatedReportConfiguration<>(reportClass) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<T> column, Object value) {
                super.applyStyleAndValueToCell(cell, column, value);
                andThen.accept(cell, value);
                return cell;
            }
        };
    }

    /** Defines the style "look" with this color and uses it for all cells. */
    private static ReportConfiguration<Plain> colored(String sheetName, IndexedColors color) {
        return new AnnotatedReportConfiguration<>(Plain.class) {
            @Override
            public String getReportSheetName() {
                return sheetName;
            }

            @Override
            public void createStyles(CellStyler styler) {
                super.createStyles(styler);
                styler.reset().withFontColor(color).as("look");
            }

            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Plain> column, Object value) {
                super.applyStyleAndValueToCell(cell, column, value).usingStyle("look");
                // What an override asks the workbook for is that of its report as well.
                assertThat(cell.workbook().cellStyler().usingStyle("look")).isNotNull();
                return cell;
            }
        };
    }

    @ParameterizedTest
    @EnumSource(Way.class)
    void keepsItsOwnStyles(Way way) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_STREAM);
        workbook.generateStyles(styles -> styles.withFontColor(IndexedColors.BLUE).as("look"));
        workbook.sheet("Before").nextCell().usingStyle("look").havingValue("blue");
        ReportGenerator reports = ReportGenerator.into(workbook);
        way.apply(reports, List.of(new Plain("red", 1)), colored("Red", IndexedColors.RED));
        way.apply(reports, List.of(new Plain("green", 1)), colored("Green", IndexedColors.GREEN));
        workbook.sheet("After").streamRows(List.of("blue"), (row, text) -> row.nextCell().usingStyle("look").havingValue(text));

        for (int i = 0; i < 2; i++) {
            Workbook written = saveAndReopen(workbook.createWorkbook());
            assertThat(fontColor(written, "Before", 0)).isEqualTo(IndexedColors.BLUE.getIndex());
            assertThat(fontColor(written, "Red", 3)).isEqualTo(IndexedColors.RED.getIndex());
            assertThat(fontColor(written, "Green", 3)).isEqualTo(IndexedColors.GREEN.getIndex());
            assertThat(fontColor(written, "After", 0)).isEqualTo(IndexedColors.BLUE.getIndex());
        }
    }

    private static short fontColor(Workbook workbook, String sheet, int row) {
        Cell cell = workbook.getSheet(sheet).getRow(row).getCell(0);
        return workbook.getFontAt(cell.getCellStyle().getFontIndex()).getColor();
    }

    @Test
    void namesTheRecordThatCannotBeWritten(@TempDir Path directory) throws IOException {
        List<Plain> records = new ArrayList<>(Collections.nCopies(200, new Plain("fine", 1)));
        records.set(149, new Plain("x".repeat(40_000), 1));
        Throwable normal = catchThrowable(() -> ReportGenerator.createReport(records, Plain.class));
        Path file = Files.writeString(directory.resolve("report.xlsx"), "before");

        ReportGenerator reports = ReportGenerator.createStreamedReport(records, Plain.class);

        assertThatIllegalArgumentException().isThrownBy(() -> reports.writeTo(file)).withMessage(normal.getMessage())
            .withMessageStartingWith("Property 'name' of record 150 has 40000 characters");
        assertThat(file).hasContent("before");
        assertThat(directory.toFile().list()).containsExactly("report.xlsx");
        records.set(149, new Plain("fine", 1));
        assertThat(saveAndReopen(reports.createWorkbook()).getSheet("Plain").getLastRowNum()).isEqualTo(202);
    }

    record Formatted(@ReportColumn(totalFunction = TotalsRowFunction.SUM) Integer first,
                     @ReportColumn(totalFunction = TotalsRowFunction.SUM) Integer second, @ReportColumn String text) {
    }

    /** The first record has another format than the others. */
    private static ReportConfiguration<Formatted> withFormatsOfEachRecord() {
        return writing(Formatted.class, (cell, value) -> {
            if (cell.columnNum() < 2) {
                cell.withNumberFormat(cell.rowNum() == 3 ? "0.0%" : "0.000");
            }
        });
    }

    @GeneratedParametersTest
    void givesTotalsTheFormatOfANormalReport(boolean firstHasValue, boolean lastHasValue) {
        List<Formatted> records = List.of(new Formatted(null, firstHasValue ? 1 : null, "a"), new Formatted(null, null, "b"),
            new Formatted(null, lastHasValue ? 2 : null, "c"));
        List<String> expected = written(Way.NORMAL.apply(ReportGenerator.createNewWorkbook(), records, withFormatsOfEachRecord()));
        assertThat(expected).anyMatch(line -> line.startsWith("A7 =SUBTOTAL") && line.contains(" 0.0% "));

        for (Way way : List.of(Way.RECORDS, Way.STREAM)) {
            ReportGenerator reports = way.apply(ReportGenerator.createNewWorkbook(), records, withFormatsOfEachRecord());
            assertThat(written(reports)).isEqualTo(expected);
            assertThat(written(reports)).isEqualTo(expected);
        }
    }

    /** What a getter throws, or nothing. */
    @Report
    static final class Failing {
        private final Throwable failure;

        Failing(Throwable failure) {
            this.failure = failure;
        }

        @ReportColumn
        public String getText() throws Throwable {
            if (failure != null) {
                throw failure;
            }
            return "fine";
        }
    }

    static Stream<Arguments> failures() {
        String read = "Property 'text' of record 2 cannot be read: ";
        return Stream.of(
            arguments(new IllegalStateException("closed"), IllegalStateException.class, read + "closed"),
            arguments(new NumberFormatException("no number"), IllegalArgumentException.class, read + "no number"),
            arguments(new NullPointerException("no name"), NullPointerException.class, read + "no name"),
            arguments(new UnsupportedOperationException(), IllegalStateException.class, read + "java.lang.UnsupportedOperationException"),
            arguments(new IOException("disk"), IllegalStateException.class, read + "disk"));
    }

    private static Throwable failureOf(Way way, List<Failing> records) {
        return catchThrowable(() -> way.apply(ReportGenerator.createNewWorkbook(), records, Failing.class).createWorkbook());
    }

    @ParameterizedTest
    @MethodSource("failures")
    void namesTheRecordWhoseGetterFails(Throwable failure, Class<?> type, String message) {
        for (Way way : Way.values()) {
            assertThat(failureOf(way, List.of(new Failing(null), new Failing(failure)))).isExactlyInstanceOf(type).hasMessage(message).cause().isSameAs(failure);
        }
    }

    @Test
    void passesOnTheErrorOfAGetter() {
        Error error = new AssertionError("bug");
        for (Way way : Way.values()) {
            assertThat(failureOf(way, List.of(new Failing(error)))).isSameAs(error);
        }
    }

    @Test
    void unwrapsOnlyWhatHasACause() {
        Throwable without = new UndeclaredThrowableException(null, "nothing");
        for (Way way : Way.values()) {
            assertThat(failureOf(way, List.of(new Failing(without)))).isInstanceOf(IllegalStateException.class).cause().isSameAs(without);
        }
    }

    record Shouted(@ReportColumn(formatter = Shout.class) String name) {
    }

    static final class Shout implements Function<String, String> {
        @Override
        public String apply(String name) {
            return name.toUpperCase(Locale.ROOT);
        }
    }

    @Test
    void namesARecordThatIsNullAndOneWhoseFormatterFails() {
        for (Way way : Way.values()) {
            assertThat(failureOf(way, Arrays.asList(new Failing(null), null))).isExactlyInstanceOf(NullPointerException.class).hasMessage("Record 2 is null")
                .hasCauseInstanceOf(NullPointerException.class);
            assertThat(catchThrowable(() -> way.apply(ReportGenerator.createNewWorkbook(), List.of(new Shouted("a"), new Shouted(null)), Shouted.class).createWorkbook()))
                .isExactlyInstanceOf(NullPointerException.class).hasMessageStartingWith("Property 'name' of record 2 cannot be read: ");
        }
    }

    @Test
    void saysWhatAGetterDidToTheWorkbook() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        Object value = new Object() {
            @Override
            public String toString() {
                workbook.sheet("Other");
                return "text";
            }
        };
        @Report
        record Touching(@ReportColumn Object own) {
        }
        ReportGenerator reports = ReportGenerator.into(workbook).applyStreamedReport(List.of(new Touching(value)), Touching.class);

        assertThatIllegalStateException().isThrownBy(reports::createWorkbook).withMessage("Property 'own' of record 1 cannot be read: "
            + "The code of a streamed report can only write its own row, which is row 4 of sheet 'Touching'. It cannot go to the sheet 'Other'");
    }

    private static ReportConfiguration<Plain> with(TableConfiguration table) {
        return new AnnotatedReportConfiguration<>(Plain.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return table;
            }
        };
    }

    @GeneratedParametersTest
    void refusesMoreRecordsThanFit(boolean withTotals) {
        TableTotals totals = withTotals ? TableTotals.labeled("Total") : TableTotals.NONE;
        int room = withTotals ? 2 : 3;
        for (int count = room; count <= room + 1; count++) {
            WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_STREAM);
            // The title and the header take 4 rows with the blank ones.
            workbook.sheet("Plain").cell(1_048_575 - 7, 0).havingValue("above");
            ReportGenerator reports = ReportGenerator.into(workbook)
                .applyStreamedReport(Collections.nCopies(count, new Plain("a", 1)), with(new DefaultTableConfiguration(TableStyle.NONE, totals)));
            if (count == room) {
                assertThat(saveAndReopen(reports.createWorkbook()).getSheet("Plain").getLastRowNum()).isEqualTo(1_048_575);
            } else {
                assertThatIllegalArgumentException().isThrownBy(reports::createWorkbook)
                    .withMessageStartingWith("The report has more records than fit on sheet 'Plain', which ends at row 1048576");
            }
        }
    }

    @Report(title = "x")
    @CalculatedColumn(header = "Self", formula = "[@Self]+1")
    record Circle(@ReportColumn int number) {
    }

    @Report
    record SameHeaders(@ReportColumn(columnHeader = "a") int first, @ReportColumn(columnHeader = "A") int second) {
    }

    @Report
    record WrongFormat(@ReportColumn(numberFormat = "0.0 kg") double weight) {
    }

    static Stream<Arguments> wrong() {
        return Stream.of(
            arguments("the calculated columns", new AnnotatedReportConfiguration<>(Circle.class)),
            arguments("the headers", new AnnotatedReportConfiguration<>(SameHeaders.class)),
            arguments("a number format", new AnnotatedReportConfiguration<>(WrongFormat.class)),
            arguments("the name of the table", with(new DefaultTableConfiguration(null).withName("no name"))),
            arguments("a name that another table has", with(new DefaultTableConfiguration(null).withName("Taken"))),
            arguments("a total of no column", with(new DefaultTableConfiguration(null, TableTotals.NONE.with("c", TotalsRowFunction.SUM)))),
            arguments("the label of the totals", with(new DefaultTableConfiguration(null, TableTotals.labeled("x".repeat(40_000))))),
            arguments("the formula of a total", with(new DefaultTableConfiguration(null, TableTotals.NONE.withFormula(0, "SUM(")))),
            arguments("a style that does not exist", new AnnotatedReportConfiguration<>(Plain.class) {
                @Override
                public String getReportTitleStyleName() {
                    return "missing";
                }
            }),
            arguments("a title that is too long", new AnnotatedReportConfiguration<>(Plain.class) {
                @Override
                public String getReportTitle() {
                    return "x".repeat(40_000);
                }
            }),
            arguments("a sheet without room", new AnnotatedReportConfiguration<>(Plain.class) {
                @Override
                public String getReportSheetName() {
                    return "Full";
                }
            }));
    }

    @ParameterizedTest(name = "{0}")
    @MethodSource("wrong")
    <T> void refusesAtOnceWhatIsWrongWithAnyRecords(String what, ReportConfiguration<T> configuration) {
        List<Throwable> failures = new ArrayList<>();
        for (Way way : Way.values()) {
            WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
            workbook.sheet("Other").startTable().havingValue("a").nextRow().nextCell().havingValue(1)
                .endTable(new DefaultTableConfiguration(TableStyle.NONE).withName("Taken"));
            workbook.sheet("Full").cell(1_048_573, 0).havingValue("low");
            List<String> before = describe(saveAndReopen(workbook.createWorkbook()));

            failures.add(catchThrowable(() -> way.apply(ReportGenerator.into(workbook), List.<T>of(), configuration)));

            assertThat(describe(saveAndReopen(workbook.createWorkbook()))).isEqualTo(before);
        }
        assertThat(failures).allSatisfy(failure -> assertThat(failure).isInstanceOf(IllegalArgumentException.class).hasMessage(failures.get(0).getMessage()));
    }

    @Test
    void needsRecordsAndNoOpenTable() {
        ReportGenerator reports = ReportGenerator.createNewWorkbook();
        assertThatNullPointerException().isThrownBy(() -> reports.applyStreamedReport(null, Plain.class)).withMessage("data");
        assertThatNullPointerException().isThrownBy(() -> reports.applyStreamedReportFrom(null, Plain.class)).withMessage("streams");
        ReportGenerator noStream = ReportGenerator.createStreamedReportFrom(() -> null, Plain.class);
        assertThatNullPointerException().isThrownBy(noStream::createWorkbook).withMessage("The supplier of the streamed report returned null");

        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Notes").startTable().havingValue("Note");
        assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook).applyStreamedReport(List.of(), Plain.class))
            .withMessage("The table on sheet 'Notes' is still open: call endTable before applyStreamedReport");
        assertThatIllegalStateException().isThrownBy(() -> ReportGenerator.into(workbook).applyStreamedReportFrom(Stream::empty, Plain.class))
            .withMessage("The table on sheet 'Notes' is still open: call endTable before applyStreamedReportFrom");
    }

    @Test
    void refusesRecordsThatAreUsedUp() {
        Stream<Plain> records = Stream.of(new Plain("a", 1));
        ReportGenerator reports = ReportGenerator.createStreamedReport(asIterable(records), Plain.class);
        written(reports);

        assertThatIllegalStateException().isThrownBy(reports::createWorkbook)
            .withMessageStartingWith("The records of the streamed report are used up already, by an earlier workbook");
    }

    private static <T> Iterable<T> asIterable(Stream<T> stream) {
        var iterator = stream.iterator();
        return () -> iterator;
    }

    @Test
    void mustComeLastOnItsSheet() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        ReportGenerator reports = ReportGenerator.into(workbook).applyStreamedReport(List.of(new Plain("a", 1)), Plain.class);
        List<String> before = written(reports);
        SheetGenerator sheet = workbook.sheet("Plain");
        String last = "cannot be written, because the rows from 4 on belong to a streamed report, which must come last on its sheet";

        for (Way way : Way.values()) {
            assertThatIllegalStateException().isThrownBy(() -> way.apply(reports, List.of(new Plain("b", 2)), Plain.class))
                .withMessage("Row 4 of sheet 'Plain' " + last);
        }
        assertThatIllegalStateException().isThrownBy(sheet::nextRow).withMessage("Row 4 of sheet 'Plain' " + last);
        assertThatIllegalStateException().isThrownBy(() -> sheet.cell("H9")).withMessage("Row 9 of sheet 'Plain' " + last);
        assertThatIllegalStateException().isThrownBy(() -> sheet.streamRows(List.of(1), (row, i) -> row.nextCell()))
            .withMessageContaining("has streamed rows already");
        assertThat(written(reports)).isEqualTo(before);
    }

    static Stream<Arguments> waysOutOfTheRow() {
        return Stream.of(
            arguments((Consumer<CellGenerator>) CellGenerator::nextRow, "add another row"),
            arguments((Consumer<CellGenerator>) cell -> cell.sheet("Other"), "go to the sheet 'Other'"),
            arguments((Consumer<CellGenerator>) CellGenerator::startTable, "start a table"),
            arguments((Consumer<CellGenerator>) cell -> cell.sheet().cell("A1"), "go to row 1 of sheet 'Plain'"),
            arguments((Consumer<CellGenerator>) cell -> cell.cellStyler().as("mine"), "define the style 'mine'. Define it before"),
            arguments((Consumer<CellGenerator>) cell -> cell.sheet().autosize(20), "autosize a column. Call autosize on the sheet before"));
    }

    @ParameterizedTest(name = "{1}")
    @MethodSource("waysOutOfTheRow")
    void canOnlyWriteTheRowOfItsRecord(Consumer<CellGenerator> wayOut, String what) {
        ReportGenerator reports = ReportGenerator.createStreamedReport(List.of(new Plain("a", 1)), writing(Plain.class, (cell, value) -> wayOut.accept(cell)));

        assertThatIllegalStateException().isThrownBy(reports::createWorkbook)
            .withMessage("The code of a streamed report can only write its own row, which is row 4 of sheet 'Plain'. It cannot " + what);
    }

    @Test
    void cannotChangeARecordThatIsWritten() {
        List<CellGenerator> kept = new ArrayList<>();
        ReportGenerator reports = ReportGenerator.createStreamedReport(List.of(new Plain("a", 1)), writing(Plain.class, (cell, value) -> kept.add(cell)));
        written(reports);

        assertThatIllegalStateException().isThrownBy(() -> kept.get(0).havingValue("b"))
            .withMessage("Row 4 of sheet 'Plain' is written already. It can only be changed while the report writes its record");
    }

    @Test
    void readsNothingBeforeTheWorkbookIsCreated() {
        AtomicInteger read = new AtomicInteger();
        Iterable<Plain> records = () -> {
            read.incrementAndGet();
            return List.of(new Plain("a", 1)).iterator();
        };
        ReportGenerator reports = ReportGenerator.createStreamedReport(records, Plain.class);
        assertThat(read).hasValue(0);

        Sheet sheet = saveAndReopen(reports.createWorkbook()).getSheet("Plain");

        assertThat(read).hasValue(1);
        assertThat(sheet.getRow(3).getCell(0).getStringCellValue()).isEqualTo("a");
    }
}
