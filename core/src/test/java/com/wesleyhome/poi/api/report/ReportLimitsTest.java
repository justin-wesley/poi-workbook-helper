package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.DefaultTableConfiguration;
import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.TableStyle;
import com.wesleyhome.poi.api.TableTotals;
import com.wesleyhome.poi.api.report.CodedColumn.CodedReport;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.number.IntSource;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.util.Iterator;
import java.util.List;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.function.BiFunction;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** Reports that no sheet can hold. They are refused before anything is written. */
class ReportLimitsTest {

    private static final int MAX_LENGTH = 32_767;

    @Report(sheetName = "Mixed")
    record Mixed(@ReportColumn Object value, @ReportColumn(columnType = ColumnType.TEXT) Object text) {
    }

    enum Text {
        STRING, BUILDER, OBJECT, LINK;

        Object of(int length) {
            String text = "x".repeat(length);
            return switch (this) {
                case STRING -> text;
                case BUILDER -> new StringBuilder(text);
                case OBJECT -> new Object() {
                    @Override
                    public String toString() {
                        return text;
                    }
                };
                case LINK -> new Link("https://example.com", text);
            };
        }
    }

    @GeneratedParametersTest
    void namesTheRecordWithATextThatIsTooLong(Text type, boolean inTextColumn) {
        Object tooLong = type.of(MAX_LENGTH + 1);
        List<Mixed> records = List.of(new Mixed("a", "b"), inTextColumn ? new Mixed("a", tooLong) : new Mixed(tooLong, "b"));

        assertThatThrownBy(() -> apply(Mixed.class, records))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining(inTextColumn ? "'text'" : "'value'").hasMessageContaining("record 2").hasMessageContaining("32767");
    }

    @GeneratedParametersTest
    void writesTheLongestText(Text type, boolean inTextColumn) {
        Object longest = type.of(MAX_LENGTH);

        XSSFSheet sheet = sheetOf(Mixed.class, inTextColumn ? new Mixed("a", longest) : new Mixed(longest, "b"));

        assertThat(cell(sheet, inTextColumn ? "B4" : "A4").getStringCellValue()).hasSize(MAX_LENGTH);
    }

    @ParameterizedTest
    @ValueSource(strings = {"title", "description"})
    void refusesAHeadingThatIsTooLong(String heading) {
        String text = "x".repeat(MAX_LENGTH + 1);

        assertThatThrownBy(() -> ReportGenerator.createNewWorkbook().applyReport(List.of(), new AnnotatedReportConfiguration<>(Mixed.class) {
            @Override
            public String getReportTitle() {
                return heading.equals("title") ? text : "Title";
            }

            @Override
            public String getReportDescriptionDetail() {
                return heading.equals("description") ? text : null;
            }
        })).isInstanceOf(IllegalArgumentException.class).hasMessageContaining(heading).hasMessageContaining("32767");
    }

    @Report(sheetName = "Formulas", title = "", description = "")
    record Formula(@ReportColumn(columnType = ColumnType.FORMULA) String result) {
    }

    @ParameterizedTest
    @ValueSource(strings = {"SUM(1", "1+", "UNKNOWN_NAME+", "SUM(UNKNOWN_NAME", ""})
    void namesTheRecordWithAFormulaThatCannotBeRead(String formula) {
        assertThatThrownBy(() -> apply(Formula.class, List.of(new Formula("1+1"), new Formula(formula))))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'result'").hasMessageContaining("record 2").hasMessageContaining("'" + formula + "'");
    }

    @Test
    void writesFormulasThatReferToOtherSheetsAndTables() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook()
            .applyReport(List.of(new Mixed(1, "a")), new AnnotatedReportConfiguration<>(Mixed.class))
            .applyReport(List.of(new Formula("=SUM(Mixed!A4)"), new Formula("SUM(Table1[VALUE])"), new Formula("SUM('Not there'!A1)"), new Formula(null)),
                new AnnotatedReportConfiguration<>(Formula.class));

        XSSFSheet sheet = generate(generator).getSheet("Formulas");

        assertThat(cell(sheet, "A2").getCellFormula()).isEqualTo("SUM(Mixed!A4)");
        assertThat(cell(sheet, "A3").getCellFormula()).isEqualTo("SUM(Table1[VALUE])");
        assertThat(cell(sheet, "A4").getCellFormula()).isEqualTo("SUM('Not there'!A1)");
    }

    /** Excel has 1,048,576 rows. One is for the header. */
    @Test
    void stopsAtTheFirstRecordThatDoesNotFit() {
        assertThat(recordsReadBeforeFailing(ReportGenerator.createNewWorkbook())).isEqualTo(1_048_576);
    }

    @Test
    void countsTheRowsAboveTheReport() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook().applyReport(List.of("a", "b"), counting());

        // The first report fills three rows, and one is left blank before the next header.
        assertThat(recordsReadBeforeFailing(generator)).isEqualTo(1_048_572);
    }

    @ParameterizedTest
    @CsvSource({"'', '', 1048576", "Title, '', 1048574", "'', Details, 1048574", "Title, Details, 1048573"})
    void countsTheRowsOfTheHeading(String title, String description, int recordsRead) {
        ReportConfiguration<String> report = new CodedReport(new CodedColumn("A", "one", ColumnType.INTEGER, record -> 1)) {
            @Override
            public String getReportTitle() {
                return title;
            }

            @Override
            public String getReportDescriptionDetail() {
                return description;
            }
        };

        assertThat(recordsReadBeforeFailing(ReportGenerator.createNewWorkbook(), report)).isEqualTo(recordsRead);
    }

    @Test
    void writesTheLongestTitle() {
        String title = "x".repeat(MAX_LENGTH);

        XSSFSheet sheet = sheetOf(new AnnotatedReportConfiguration<>(Mixed.class) {
            @Override
            public String getReportTitle() {
                return title;
            }
        }, List.of());

        assertThat(text(sheet, "A1")).isEqualTo(title);
    }

    @Test
    void leavesAFormulaToAnOverriddenMethod() {
        XSSFSheet sheet = sheetOf(overriding(ColumnType.FORMULA, "B{row}*2",
            (cell, value) -> value.replace("{row}", String.valueOf(cell.rowNum() + 1))), List.of("record"));

        assertThat(cell(sheet, "A2").getCellFormula()).isEqualTo("B2*2");
    }

    @Test
    void leavesALongTextToAnOverriddenMethod() {
        XSSFSheet sheet = sheetOf(overriding(ColumnType.TEXT, "x".repeat(40_000), (cell, value) -> value.substring(0, 100)), List.of("record"));

        assertThat(cell(sheet, "A2").getStringCellValue()).hasSize(100);
    }

    @Test
    void leavesTextInAFormulaColumnToAnOverriddenMethod() {
        ReportConfiguration<String> report = new CodedReport(new CodedColumn("A", "one", ColumnType.FORMULA, record -> "n/a")) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<String> column, Object value) {
                return cell.havingValue(value);
            }
        };

        assertThat(cell(sheetOf(report, List.of("record")), "A2").getStringCellValue()).isEqualTo("n/a");
    }

    @Test
    void checksLinksForAnOverriddenMethodToo() {
        ReportConfiguration<String> report = new CodedReport(new CodedColumn("A", "one", ColumnType.URL, record -> new Link("http://a b", "text"))) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<String> column, Object value) {
                return super.applyStyleAndValueToCell(cell, column, value);
            }
        };

        assertThatThrownBy(() -> ReportGenerator.createNewWorkbook().applyReport(List.of("record"), report))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("Property 'one' of record 1 is a link that");
    }

    private static ReportConfiguration<String> overriding(ColumnType columnType, String value, BiFunction<CellGenerator, String, String> written) {
        return new CodedReport(new CodedColumn("A", "one", columnType, record -> value)) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<String> column, Object value) {
                return super.applyStyleAndValueToCell(cell, column, written.apply(cell, (String) value));
            }
        };
    }

    @Test
    void namesTheRecordWithAFormulaWhoseStringIsTooLong() {
        assertThatThrownBy(() -> apply(Formula.class, List.of(new Formula("1+1"), new Formula("LEN(\"" + "x".repeat(256) + "\")"))))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("'result'").hasMessageContaining("record 2").hasMessageContaining("255");
    }

    static List<Arguments> longNumbers() {
        return List.of(
            Arguments.of(new BigDecimal("1E+32766"), 32_767),
            Arguments.of(new BigDecimal("1E+32767"), 32_768),
            Arguments.of(new BigDecimal("1E+40000"), 40_001),
            Arguments.of(new BigDecimal("-1E+32765"), 32_767),
            Arguments.of(new BigDecimal("-1E+32766"), 32_768),
            Arguments.of(new BigDecimal("1E-32765"), 32_767),
            Arguments.of(new BigDecimal("1E-32766"), 32_768),
            Arguments.of(new BigDecimal("-1E-32765"), 32_768),
            Arguments.of(new BigDecimal("1" + "0".repeat(32_765) + ".5"), 32_768),
            Arguments.of(new BigDecimal("0E+40000"), 1),
            Arguments.of(new BigDecimal("0E-32765"), 32_767),
            Arguments.of(BigInteger.TEN.pow(32_766), 32_767),
            Arguments.of(BigInteger.TEN.pow(32_767), 32_768));
    }

    @ParameterizedTest(name = "[{index}] {1} characters")
    @MethodSource("longNumbers")
    void countsTheDigitsOfANumberInATextColumn(Number number, int length) {
        List<Mixed> records = List.of(new Mixed("a", 1), new Mixed("a", number));

        if (length <= MAX_LENGTH) {
            assertThat(cell(sheetOf(new AnnotatedReportConfiguration<>(Mixed.class), records), "B5").getStringCellValue()).hasSize(length);
        } else {
            assertThatThrownBy(() -> apply(Mixed.class, records))
                .isInstanceOf(IllegalArgumentException.class)
                .hasMessageContaining("Property 'text' of record 2 has " + length + " characters");
        }
    }

    /** Written out, this number has a billion digits. */
    @Test
    void refusesAHugeNumberWithoutWritingItOut() {
        assertThatThrownBy(() -> apply(Mixed.class, List.of(new Mixed("a", new BigDecimal("1E+2147483647")))))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("has 2147483648 characters");
    }

    /** One row is left blank before the next header, and a table needs a row below that. */
    @Test
    void writesAReportIntoTheLastTwoRows() {
        XSSFSheet sheet = generate(endingAtRow(1_048_573).applyReport(List.of("a"), counting())).getSheetAt(0);

        assertThat(text(sheet, "A1048575")).isEqualTo("one");
        assertThat(text(sheet, "A1048576")).isEqualTo("1");
    }

    @Test
    void writesAnEmptyReportIntoTheLastTwoRows() {
        XSSFSheet sheet = generate(endingAtRow(1_048_573).applyReport(List.of(), counting())).getSheetAt(0);

        assertThat(sheet.getTables()).extracting(ReportSheets::area).contains("A1048575:A1048576");
    }

    @GeneratedParametersTest
    void refusesAReportThatStartsTooLow(@IntSource(values = {1_048_574, 1_048_575, 1_048_576}) int lastRow, boolean empty) {
        ReportGenerator generator = endingAtRow(lastRow);

        if (empty) {
            assertThatThrownBy(() -> generator.applyReport(List.of(), counting()))
                .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("Coded").hasMessageContaining("1048576");
        } else {
            assertThat(recordsReadBeforeFailing(generator)).isZero();
        }
        assertThat(generate(generator).getSheetAt(0).getTables()).hasSize(1);
    }

    @GeneratedParametersTest
    void leavesARowForTheTotals(boolean empty) {
        List<String> records = empty ? List.of() : List.of("a");

        assertThat(generate(endingAtRow(1_048_572).applyReport(records, totaled())).getSheetAt(0).getTables())
            .extracting(ReportSheets::area).contains("A1048574:A1048576");
        assertThatThrownBy(() -> endingAtRow(1_048_573).applyReport(records, totaled()))
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("starts too low");
        assertThat(recordsReadBeforeFailing(endingAtRow(1_048_572), totaled())).isEqualTo(2);
    }

    @Test
    void countsTheTotalsRowOfTheReportAbove() {
        assertThat(recordsReadBeforeFailing(endingAtRow(1_048_569).applyReport(List.of("a"), totaled()))).isEqualTo(2);
        assertThat(recordsReadBeforeFailing(endingAtRow(1_048_570).applyReport(List.of("a"), totaled()))).isZero();
    }

    private static ReportConfiguration<String> totaled() {
        return new CodedReport(new CodedColumn("A", "one", ColumnType.INTEGER, record -> 1)) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return new DefaultTableConfiguration(TableStyle.TABLE_STYLE_LIGHT_1, TableTotals.NONE.with("one", TotalsRowFunction.SUM));
            }
        };
    }

    /** A generator whose sheet is used up to the given row, without the time it takes to fill it. */
    private static ReportGenerator endingAtRow(int rowNumber) {
        return ReportGenerator.createNewWorkbook().applyReport(List.of("a"), new CodedReport(new CodedColumn("A", "one", ColumnType.INTEGER, record -> 1)) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<String> column, Object value) {
                super.applyStyleAndValueToCell(cell, column, value).sheet().row(rowNumber - 1);
                return cell;
            }
        });
    }

    private static int recordsReadBeforeFailing(ReportGenerator generator) {
        return recordsReadBeforeFailing(generator, counting());
    }

    private static int recordsReadBeforeFailing(ReportGenerator generator, ReportConfiguration<String> report) {
        AtomicInteger count = new AtomicInteger();
        Iterable<String> endless = () -> new Iterator<>() {
            @Override
            public boolean hasNext() {
                return true;
            }

            @Override
            public String next() {
                count.incrementAndGet();
                return "x";
            }
        };
        assertThatThrownBy(() -> generator.applyReport(endless, report))
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("1048576").hasMessageContaining("Coded");
        return count.get();
    }

    private static ReportConfiguration<String> counting() {
        return new CodedReport(new CodedColumn("A", "one", ColumnType.INTEGER, record -> 1));
    }

    private static <T> void apply(Class<T> reportClass, List<T> records) {
        ReportGenerator.createNewWorkbook().applyReport(records, new AnnotatedReportConfiguration<>(reportClass));
    }
}
