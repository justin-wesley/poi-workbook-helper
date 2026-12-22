package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;

class ReportSheetLayoutTest {

    @Report(sheetName = "Rows")
    record Row(@ReportColumn String name, @ReportColumn int count, @ReportColumn boolean done) {
    }

    private static final List<Row> ROWS = List.of(new Row("a", 1, true), new Row("b", 2, false));

    @Test
    void givesAnEmptyReportAFullWidthTableWithOneBlankRow() {
        XSSFSheet sheet = sheetOf(Row.class);

        assertThat(area(table(sheet))).isEqualTo("A3:C4");
        assertThat(headers(sheet)).containsExactly("NAME", "COUNT", "DONE");
        assertThat(rowTexts(sheet, 4)).containsExactly("", "", "");
        assertThat(sheet.getMergedRegions()).containsExactly(CellRangeAddress.valueOf("A1:C1"));
    }

    @Test
    void startsBelowAnEmptyReportOnTheSameSheet() {
        XSSFSheet sheet = generate(ReportGenerator.createNewWorkbook()
            .applyReport(List.of(), on("X"))
            .applyReport(ROWS, on("X"))).getSheet("X");

        assertThat(areas(sheet)).containsExactlyInAnyOrder("A3:C4", "A8:C10");
    }

    @Test
    void returnsToAnEarlierSheetBelowItsContent() {
        XSSFWorkbook workbook = generate(ReportGenerator.createNewWorkbook()
            .applyReport(ROWS, on("X"))
            .applyReport(ROWS, on("Y"))
            .applyReport(ROWS, on("X")));

        assertThat(areas(workbook.getSheet("X"))).containsExactlyInAnyOrder("A3:C5", "A9:C11");
        assertThat(areas(workbook.getSheet("Y"))).containsExactly("A3:C5");
        assertThat(text(workbook.getSheet("X"), "A7")).isEqualTo("X");
    }

    @ParameterizedTest
    @CsvSource({
        "a/b, a b",
        "Sales, SALES",
        "a/b, A B",
        "A name of more than 31 characters 1, A name of more than 31 characters 2"
    })
    void stacksReportsWhoseSheetNamesAreTheSameToExcel(String first, String second) {
        XSSFWorkbook workbook = generate(ReportGenerator.createNewWorkbook()
            .applyReport(ROWS, on("Other"))
            .applyReport(ROWS, on(first))
            .applyReport(ROWS, on("Other"))
            .applyReport(ROWS, on(second)));

        assertThat(workbook.getNumberOfSheets()).isEqualTo(2);
        assertThat(areas(workbook.getSheet(first.replace('/', ' ').substring(0, Math.min(first.length(), 31)))))
            .containsExactlyInAnyOrder("A3:C5", "A9:C11");
        assertThat(areas(workbook.getSheet("Other"))).containsExactlyInAnyOrder("A3:C5", "A9:C11");
    }

    @Test
    void sizesColumnsToTheirContent() {
        XSSFSheet sheet = sheetOf(Row.class, new Row("a name far longer than its header", 1, true));

        assertThat(sheet.getColumnWidth(0)).isGreaterThan(sheet.getColumnWidth(1));
    }

    private static List<String> areas(XSSFSheet sheet) {
        return sheet.getTables().stream().map(ReportSheets::area).toList();
    }

    private static ReportConfiguration<Row> on(String sheetName) {
        return new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportSheetName() {
                return sheetName;
            }
        };
    }
}
