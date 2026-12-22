package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.report.ColumnType;
import com.wesleyhome.poi.api.report.ReportGenerator;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.MethodSource;

import java.io.IOException;
import java.io.UncheckedIOException;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.OffsetDateTime;
import java.time.ZoneId;
import java.time.ZoneOffset;
import java.time.ZonedDateTime;
import java.util.Calendar;
import java.util.Date;
import java.util.GregorianCalendar;
import java.util.List;
import java.util.TimeZone;
import java.util.function.UnaryOperator;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.within;
import static org.junit.jupiter.params.provider.Arguments.arguments;

/** Dates and times in cells whose styles say nothing about the number format. */
class DateFormatTest {

    private static final LocalDate DAY = LocalDate.of(2026, 1, 15);
    private static final LocalDateTime MOMENT = DAY.atTime(13, 45);
    /** The number of the day in Excel, and of the time as a part of a day. */
    private static final double DAY_NUMBER = 46037;
    private static final double TIME_NUMBER = 0.572916666666667;

    enum Value {
        LOCAL_DATE(DAY, "m/d/yy", DAY_NUMBER),
        SQL_DATE(java.sql.Date.valueOf(DAY), "m/d/yy", DAY_NUMBER),
        DATE(new Date(Timestamp.valueOf(MOMENT).getTime()), "m/d/yy", DAY_NUMBER + TIME_NUMBER),
        CALENDAR(calendar(MOMENT, "Asia/Tokyo"), "m/d/yy", DAY_NUMBER + TIME_NUMBER),
        LOCAL_DATE_TIME(MOMENT, "m/d/yy h:mm", DAY_NUMBER + TIME_NUMBER),
        TIMESTAMP(Timestamp.valueOf(MOMENT), "m/d/yy h:mm", DAY_NUMBER + TIME_NUMBER),
        ZONED_DATE_TIME(ZonedDateTime.of(MOMENT, ZoneId.of("Asia/Tokyo")), "m/d/yy h:mm", DAY_NUMBER + TIME_NUMBER),
        OFFSET_DATE_TIME(OffsetDateTime.of(MOMENT, ZoneOffset.ofHours(-11)), "m/d/yy h:mm", DAY_NUMBER + TIME_NUMBER),
        LOCAL_TIME(MOMENT.toLocalTime(), "h:mm", TIME_NUMBER),
        SQL_TIME(Time.valueOf(MOMENT.toLocalTime()), "h:mm", TIME_NUMBER);

        private final Object value;
        private final String format;
        private final double number;

        Value(Object value, String format, double number) {
            this.value = value;
            this.format = format;
            this.number = number;
        }
    }

    private static Calendar calendar(LocalDateTime moment, String zone) {
        return GregorianCalendar.from(moment.atZone(ZoneId.of(zone)));
    }

    private static Row firstRow(CellGenerator cell) {
        return saveAndReopen(cell.createWorkbook()).getSheetAt(0).getRow(0);
    }

    private static String format(Cell cell) {
        return cell.getCellStyle().getDataFormatString();
    }

    @GeneratedParametersTest
    void looksLikeADate(Value value, WorkbookType type) {
        Cell cell = firstRow(WorkbookGenerator.createSheet(type).nextCell().havingValue(value.value)).getCell(0);

        assertThat(format(cell)).isEqualTo(value.format);
        assertThat(cell.getNumericCellValue()).isEqualTo(value.number, within(1e-9));
    }

    enum Chosen {
        INLINE("0.0", cell -> cell.withNumberFormat("0.0")),
        GENERAL("General", cell -> cell.withNumberFormat("General")),
        EMPTY("General", cell -> cell.withNumberFormat("")),
        LONG_DATE("m/d/yy h:mm AM/PM", CellGenerator::withDateTimeFormat),
        NAMED("0.00", cell -> cell.usingStyle("two decimals")),
        NAMED_BELOW_ANOTHER("0.00", cell -> cell.usingStyles("two decimals", "red"));

        private final String format;
        private final UnaryOperator<CellGenerator> choice;

        Chosen(String format, UnaryOperator<CellGenerator> choice) {
            this.format = format;
            this.choice = choice;
        }
    }

    @GeneratedParametersTest
    void hasTheFormatThatWasChosen(Chosen chosen, boolean beforeTheValue) {
        CellGenerator cell = WorkbookGenerator.createNewWorkbook()
            .generateStyles(styler -> styler.withNumberFormat("0.00").as("two decimals").reset().withFontColor(IndexedColors.RED).as("red"))
            .nextCell();

        cell = beforeTheValue ? chosen.choice.apply(cell).havingValue(DAY) : chosen.choice.apply(cell.havingValue(DAY));

        assertThat(format(firstRow(cell).getCell(0))).isEqualTo(chosen.format);
    }

    @Test
    void keepsOtherStyling() {
        Row row = firstRow(WorkbookGenerator.createNewWorkbook()
            .generateStyles(styler -> styler.withBackgroundColor(IndexedColors.RED).as("red"))
            .nextCell().havingValue(DAY).usingStyle("red")
            .nextCell().havingValue(1).usingStyle("red")
            .nextCell().havingValue(MOMENT).usingStyle("red")
            .nextCell().havingValue(DAY).withBackgroundColor(IndexedColors.RED));

        assertThat(row).extracting(DateFormatTest::format).containsExactly("m/d/yy", "General", "m/d/yy h:mm", "m/d/yy");
        assertThat(row).allSatisfy(cell -> assertThat(cell.getCellStyle().getFillForegroundColor()).isEqualTo(IndexedColors.RED.getIndex()));
        assertThat(row.getCell(3).getCellStyle().getIndex()).isEqualTo(row.getCell(0).getCellStyle().getIndex());
    }

    @Test
    void formatsMergedCells() {
        assertThat(format(firstRow(WorkbookGenerator.createSheet().nextCell().havingValue(DAY).mergeWithNextXCells(2)).getCell(0))).isEqualTo("m/d/yy");
    }

    @Test
    void followsTheLastValue() {
        Row row = firstRow(WorkbookGenerator.createSheet()
            .nextCell().havingValue(DAY).havingValue(5)
            .nextCell().havingValue(5).havingValue(DAY)
            .nextCell().havingValue(DAY).withFormula("1+1"));

        assertThat(row).extracting(DateFormatTest::format).containsExactly("General", "m/d/yy", "General");
    }

    /** The style is for other cells, whose values are not necessarily dates. */
    @Test
    void isNotPartOfAStyleThatIsSavedFromTheCell() {
        Row row = firstRow(WorkbookGenerator.createSheet()
            .nextCell().havingValue(DAY).withBoldFont().as("bold date")
            .nextCell().havingValue(5).usingStyle("bold date"));

        assertThat(row).extracting(DateFormatTest::format).containsExactly("m/d/yy", "General");
    }

    @ParameterizedTest
    @EnumSource
    void needsOneStyleForAllCells(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        for (int i = 0; i < 50; i++) {
            sheet.nextRow().nextCell().havingValue(DAY.plusDays(i)).nextCell().havingValue(DAY).withDateFormat();
        }

        try (Workbook one = WorkbookGenerator.createSheet(type).nextCell().havingValue(DAY).createWorkbook(); Workbook many = sheet.createWorkbook()) {
            assertThat(many.getNumCellStyles()).isEqualTo(one.getNumCellStyles());
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    @GeneratedParametersTest
    void doesNotCountAsAFormatOfTheUser(WorkbookType type, boolean first) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        if (first) {
            addOneOfEach(sheet);
        }
        for (int i = 0; i < 206; i++) {
            sheet.nextRow().nextCell().havingValue(i).withNumberFormat("0 \"" + i + "\"");
        }
        if (!first) {
            addOneOfEach(sheet);
        }

        assertThat(saveAndReopen(sheet.createWorkbook()).getSheetAt(0).getLastRowNum()).isEqualTo(206);
    }

    private static void addOneOfEach(SheetGenerator sheet) {
        RowGenerator row = sheet.nextRow();
        for (Value value : Value.values()) {
            row.nextCell().havingValue(value.value);
        }
    }

    @GeneratedParametersTest
    void isInheritedByTheTotalOfTheColumn(Value value) {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .startTable().havingValue("When").nextCell().havingValue("Count")
            .nextRow().nextCell().havingValue(value.value).nextCell().havingValue(value.value)
            .endTable(TableStyle.NONE, TableTotals.NONE.with("When", TotalsRowFunction.MAX).with("Count", TotalsRowFunction.COUNT))
            .createWorkbook()).getSheetAt(0);

        assertThat(format(sheet.getRow(2).getCell(0))).isEqualTo(value.format);
        assertThat(sheet.getRow(2).getCell(0).getNumericCellValue()).isEqualTo(value.number, within(1e-9));
        assertThat(format(sheet.getRow(2).getCell(1))).isEqualTo("General");
    }

    @Test
    void autosizesTheColumnForTheFormattedDate() {
        Sheet sheet = WorkbookGenerator.createSheet()
            .nextCell().havingValue(MOMENT).autosize()
            .nextCell().havingValue(MOMENT).withNumberFormat("m/d/yy h:mm").autosize()
            .createWorkbook().getSheetAt(0);

        assertThat(sheet.getColumnWidth(0)).isEqualTo(sheet.getColumnWidth(1));
    }

    record Times(LocalTime start, Time end, Calendar day, ZonedDateTime moment, OffsetDateTime other, LocalDateTime local, Date date) {
    }

    /** The column types DATE and TIMESTAMP have formats of their own, and there is none for a time. */
    @Test
    void looksLikeADateInAReport() {
        Times times = new Times(MOMENT.toLocalTime(), Time.valueOf("13:45:00"), calendar(MOMENT, "Asia/Tokyo"), MOMENT.atZone(ZoneOffset.UTC),
            MOMENT.atOffset(ZoneOffset.UTC), MOMENT, new Date(Timestamp.valueOf(MOMENT).getTime()));

        Row row = saveAndReopen(ReportGenerator.createReport(List.of(times), Times.class).createWorkbook()).getSheetAt(0).getRow(3);

        assertThat(row).extracting(DateFormatTest::format).containsExactly("h:mm", "h:mm", "m/d/yy", "m/d/yy h:mm AM/PM", "m/d/yy h:mm AM/PM",
            "m/d/yy h:mm AM/PM", "m/d/yy");
        assertThat(row).allSatisfy(cell -> assertThat(cell.getCellType()).isEqualTo(CellType.NUMERIC));
        assertThat(new DataFormatter().formatCellValue(row.getCell(0))).isEqualTo("13:45");
    }

    /** As the value says, and not when it is that moment elsewhere. */
    @Test
    void keepsTheTimeOfAnotherZone() {
        TimeZone original = TimeZone.getDefault();
        TimeZone.setDefault(TimeZone.getTimeZone("America/New_York"));
        try {
            LocalDateTime skipped = LocalDateTime.of(2026, 3, 8, 2, 30);
            Row row = firstRow(WorkbookGenerator.createSheet()
                .nextCell().havingValue(skipped.atZone(ZoneOffset.UTC))
                .nextCell().havingValue(skipped.atOffset(ZoneOffset.UTC))
                .nextCell().havingValue(calendar(skipped, "UTC")));

            assertThat(row).extracting(Cell::getLocalDateTimeCellValue).containsOnly(skipped);
        } finally {
            TimeZone.setDefault(original);
        }
    }

    @Test
    void keepsTheMillisecondsOfAnOldStyleTime() {
        LocalTime time = LocalTime.of(13, 45, 30, 123_000_000);

        assertThat(firstRow(WorkbookGenerator.createSheet().nextCell().havingValue(new Time(Timestamp.valueOf(DAY.atTime(time)).getTime()))).getCell(0)
            .getNumericCellValue()).isEqualTo(time.toNanoOfDay() / 86_400e9, within(1e-10));
    }

    static List<Arguments> changeable() {
        long time = Timestamp.valueOf(MOMENT).getTime();
        Timestamp exact = Timestamp.valueOf(MOMENT);
        exact.setNanos(123_456_789);
        Calendar tokyo = calendar(MOMENT, "Asia/Tokyo");
        return List.of(
            arguments(new Date(time)), arguments(new java.sql.Date(time)), arguments(new Time(time)), arguments(exact), arguments(tokyo),
            arguments(new Date(time) {
                @Override
                public Object clone() {
                    throw new UnsupportedOperationException();
                }
            }),
            arguments(new Date(time) {
                @Override
                public Object clone() {
                    return null;
                }
            }),
            arguments(new java.sql.Date(time) {
                @Override
                public Object clone() {
                    throw new UnsupportedOperationException();
                }
            }),
            arguments(new Time(time) {
                @Override
                public Object clone() {
                    throw new UnsupportedOperationException();
                }
            }),
            arguments(new Timestamp(time) {
                {
                    setNanos(123_456_789);
                }

                @Override
                public Object clone() {
                    throw new UnsupportedOperationException();
                }
            }),
            arguments(new GregorianCalendar(TimeZone.getTimeZone("Asia/Tokyo")) {
                {
                    setTimeInMillis(tokyo.getTimeInMillis());
                }

                @Override
                public Object clone() {
                    throw new UnsupportedOperationException();
                }
            }));
    }

    private static void change(Object value) {
        if (value instanceof Calendar calendar) {
            calendar.add(Calendar.DATE, 5);
        } else {
            ((Date) value).setTime(0);
        }
    }

    /** The cells are written when the workbook is created. */
    @ParameterizedTest
    @MethodSource("changeable")
    void keepsAValueThatIsChangedLater(Object value) {
        Cell expected = firstRow(WorkbookGenerator.createSheet().nextCell().havingValue(value)).getCell(0);
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell().havingValue(value);

        change(value);

        Cell written = firstRow(cell).getCell(0);
        assertThat(written.getNumericCellValue()).isEqualTo(expected.getNumericCellValue()).isPositive();
        assertThat(format(written)).isEqualTo(format(expected));
    }

    record Changing(Object value) {
    }

    /** One object for all records, as a cursor over a database may do. */
    @ParameterizedTest
    @MethodSource("changeable")
    void keepsAValueOfAReportThatIsChangedForTheNextRecord(Object value) {
        double expected = firstRow(WorkbookGenerator.createSheet().nextCell().havingValue(value)).getCell(0).getNumericCellValue();
        Iterable<Changing> records = () -> Stream.of(1, 2).peek(number -> {
            if (number == 2) {
                change(value);
            }
        }).map(number -> new Changing(value)).iterator();

        Sheet sheet = saveAndReopen(ReportGenerator.createReport(records, Changing.class).createWorkbook()).getSheetAt(0);

        assertThat(sheet.getRow(3).getCell(0).getNumericCellValue()).isEqualTo(expected);
        assertThat(sheet.getRow(4).getCell(0).getNumericCellValue()).isNotEqualTo(expected);
    }

    record ChangingText(@ReportColumn(columnType = ColumnType.TEXT) Object value) {
    }

    static Stream<Arguments> changeableWithText() {
        long time = Timestamp.valueOf(MOMENT).getTime();
        return Stream.concat(
            // The text of a Calendar has the name of its class, which a copy without clone() cannot keep.
            changeable().stream().filter(arguments -> !(arguments.get()[0] instanceof Calendar)),
            Stream.of(
                arguments(calendar(MOMENT, "Asia/Tokyo")),
                arguments(new Date(time) {
                    @Override
                    public String toString() {
                        return "Date " + getTime();
                    }
                }),
                arguments(new GregorianCalendar() {
                    @Override
                    public String toString() {
                        return "Calendar " + getTimeInMillis();
                    }
                })));
    }

    @ParameterizedTest
    @MethodSource("changeableWithText")
    void keepsTheTextOfAValueThatIsChangedForTheNextRecord(Object value) {
        String expected = value.toString();
        Iterable<ChangingText> records = () -> Stream.of(1, 2).peek(number -> {
            if (number == 2) {
                change(value);
            }
        }).map(number -> new ChangingText(value)).iterator();

        Sheet sheet = saveAndReopen(ReportGenerator.createReport(records, ChangingText.class).createWorkbook()).getSheetAt(0);

        assertThat(sheet.getRow(3).getCell(0).getStringCellValue()).isEqualTo(expected);
        assertThat(sheet.getRow(4).getCell(0).getStringCellValue()).isEqualTo(value.toString()).isNotEqualTo(expected);
    }

    static List<Arguments> datesAfterExcelsLast() {
        LocalDate day = LocalDate.of(10_000, 1, 1);
        LocalDateTime moment = day.atTime(13, 45);
        return List.of(
            arguments(day, "+10000-01-01"),
            arguments(moment, "+10000-01-01T13:45"),
            arguments(java.sql.Date.valueOf(day), "+10000-01-01"),
            arguments(Timestamp.valueOf(moment), "+10000-01-01T13:45"),
            arguments(new Date(Timestamp.valueOf(moment).getTime()), "+10000-01-01T13:45"),
            arguments(calendar(moment, "Asia/Tokyo"), "+10000-01-01T13:45"),
            arguments(moment.atZone(ZoneOffset.UTC), "+10000-01-01T13:45Z"),
            arguments(LocalDate.MAX, "+999999999-12-31"),
            arguments(LocalDateTime.MAX, "+999999999-12-31T23:59:59.999999999"),
            arguments(OffsetDateTime.MAX, "+999999999-12-31T23:59:59.999999999-18:00"),
            // Excel rounds to seconds, which is one too many here.
            arguments(LocalDate.of(9999, 12, 31).atTime(LocalTime.MAX), "9999-12-31T23:59:59.999999999"),
            arguments(LocalDateTime.of(9999, 12, 31, 23, 59, 59, 500_000_000), "9999-12-31T23:59:59.500"));
    }

    /** Excel shows only #### for these, however wide the column is. */
    @ParameterizedTest
    @MethodSource("datesAfterExcelsLast")
    void writesDatesAfterTheLastOneOfExcelAsText(Object date, String expected) {
        for (WorkbookType type : WorkbookType.values()) {
            assertThat(firstRow(WorkbookGenerator.createSheet(type).nextCell().havingValue(date)).getCell(0).getStringCellValue()).isEqualTo(expected);
        }
    }

    @Test
    void writesTheLastDatesOfExcelAsDates() {
        Row row = firstRow(WorkbookGenerator.createSheet()
            .nextCell().havingValue(LocalDate.of(9999, 12, 31))
            .nextCell().havingValue(LocalDateTime.of(9999, 12, 31, 23, 59, 59, 499_000_000)));

        assertThat(row).extracting(Cell::getNumericCellValue).allSatisfy(number -> assertThat(number).isBetween(2_958_465.0, 2_958_465.999995));
    }

    @Test
    void leavesDatesAfterTheLastOneOfExcelOutOfTotals() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .startTable().havingValue("Until")
            .nextRow().nextCell().havingValue(DAY)
            .nextRow().nextCell().havingValue(LocalDate.MAX)
            .endTable(TableStyle.NONE, TableTotals.NONE.with("Until", TotalsRowFunction.MAX))
            .createWorkbook()).getSheetAt(0);

        assertThat(sheet.getRow(3).getCell(0).getNumericCellValue()).isEqualTo(DAY_NUMBER);
        assertThat(format(sheet.getRow(3).getCell(0))).isEqualTo("m/d/yy");
    }

    @Test
    void writesTimesBeforeTheFirstDateOfExcelAsText() {
        LocalDateTime old = LocalDateTime.of(1899, 12, 31, 13, 45);
        Row row = firstRow(WorkbookGenerator.createSheet()
            .nextCell().havingValue(old.atOffset(ZoneOffset.UTC))
            .nextCell().havingValue(old.atZone(ZoneId.of("UTC")))
            .nextCell().havingValue(calendar(old, "UTC")));

        assertThat(row).extracting(Cell::getStringCellValue).containsExactly("1899-12-31T13:45Z", "1899-12-31T13:45Z[UTC]", "1899-12-31T13:45");
    }
}
