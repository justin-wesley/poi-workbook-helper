package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.CellStyler;
import com.wesleyhome.poi.api.TableConfiguration;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import java.util.Arrays;
import java.util.List;
import java.util.function.Consumer;
import java.util.function.Function;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/** What a report that cannot be written leaves behind for the reports after it. */
class ReportFailureTest {

    @Report(sheetName = "Rows")
    record Row(@ReportColumn String name) {
    }

    @Report(sheetName = "Rows")
    record Shouted(@ReportColumn(formatter = Shout.class) String name) {
    }

    static class Shout implements Function<String, String> {
        @Override
        public String apply(String name) {
            return name.toUpperCase();
        }
    }

    @Report(sheetName = "Rows")
    record Misspelled(@ReportColumn(columnType = ColumnType.URL, urlFormattingText = "https://example.com/${nmae}") String name) {
    }

    @Report(sheetName = "Rows")
    record Site(@ReportColumn(columnType = ColumnType.URL) String address) {
    }

    enum Failure {
        NO_DATA(generator -> generator.applyReport(null, rows())),
        ITERATOR(generator -> generator.applyReport(() -> fail("connection lost"), rows())),
        FORMATTER_ON_THE_SECOND_RECORD(generator -> generator.applyReport(
            List.of(new Shouted("a"), new Shouted(null)), new AnnotatedReportConfiguration<>(Shouted.class))),
        NULL_RECORD(generator -> generator.applyReport(Arrays.asList(new Row("a"), null), rows())),
        UNKNOWN_REFERENCE_WITHOUT_RECORDS(generator -> generator.applyReport(
            List.of(), new AnnotatedReportConfiguration<>(Misspelled.class))),
        INVALID_ADDRESS(generator -> generator.applyReport(
            List.of(new Site("https://example.com/100%")), new AnnotatedReportConfiguration<>(Site.class))),
        STYLER(generator -> generator.applyReport(List.of(new Row("a")), new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public void createStyles(CellStyler cellStyler) {
                fail("no styles");
            }
        })),
        STYLE_NAME(generator -> generator.applyReport(List.of(new Row("a")), new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportTitleStyleName() {
                return fail("no style name");
            }
        })),
        TABLE_CONFIGURATION(generator -> generator.applyReport(List.of(new Row("a")), withTable(null)));

        private final Consumer<ReportGenerator> report;

        Failure(Consumer<ReportGenerator> report) {
            this.report = report;
        }
    }

    private static <T> T fail(String message) {
        throw new IllegalStateException(message);
    }

    private static ReportConfiguration<Row> rows() {
        return new AnnotatedReportConfiguration<>(Row.class);
    }

    private static ReportConfiguration<Row> withTable(TableConfiguration table) {
        return new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public TableConfiguration getTableConfiguration() {
                return table;
            }
        };
    }

    @GeneratedParametersTest
    void leavesNoTraceOfAReportThatFails(Failure failure, boolean afterAnotherReport) {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();
        if (afterAnotherReport) {
            generator.applyReport(List.of(new Row("first")), rows());
        }

        assertThatThrownBy(() -> failure.report.accept(generator)).isInstanceOf(RuntimeException.class);
        Workbook workbook = generator.createWorkbook();
        assertThat(workbook.getNumberOfSheets()).isEqualTo(1);
        assertThat(workbook.getSheetName(0)).isEqualTo(afterAnotherReport ? "Rows" : "Sheet1");

        XSSFSheet sheet = generate(generator.applyReport(List.of(new Row("next")), rows())).getSheet("Rows");
        assertThat(sheet.getTables()).extracting(ReportSheets::area)
            .containsExactlyInAnyOrder(afterAnotherReport ? new String[]{"A3:A4", "A8:A9"} : new String[]{"A3:A4"});
        assertThat(sheet.getLastRowNum()).isEqualTo(afterAnotherReport ? 8 : 3);
    }

    @Test
    void staysUsableWhenACellCannotBeWritten() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();
        ReportConfiguration<Row> failing = new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public CellGenerator applyStyleAndValueToCell(CellGenerator cell, ColumnConfiguration<Row> column, Object value) {
                return fail("no cell");
            }
        };

        assertThatThrownBy(() -> generator.applyReport(List.of(new Row("a")), failing)).hasMessage("no cell");
        assertThat(generator.createWorkbook().getSheet("Rows")).isNull();

        XSSFSheet sheet = generate(generator.applyReport(List.of(new Row("next")), rows())).getSheet("Rows");
        assertThat(headers(sheet)).containsExactly("NAME");
        assertThat(text(sheet, "A" + (sheet.getLastRowNum() + 1))).isEqualTo("next");
    }
}
