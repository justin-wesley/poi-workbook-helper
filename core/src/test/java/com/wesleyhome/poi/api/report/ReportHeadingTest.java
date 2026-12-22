package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.StringSource;
import com.wesleyhome.test.jupiter.annotations.WithNull;
import com.wesleyhome.test.jupiter.annotations.number.IntSource;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import java.util.Collections;
import java.util.List;
import java.util.Map;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;

class ReportHeadingTest {

    @Report(sheetName = "Rows")
    record Row(@ReportColumn String name) {
    }

    /** What stands above the table, without and with a title and a description. */
    private static final Map<List<Boolean>, List<String>> HEADINGS = Map.of(
        List.of(false, false), List.of(),
        List.of(true, false), List.of("Title", ""),
        List.of(false, true), List.of("Details", ""),
        List.of(true, true), List.of("Title", "Details", ""));

    @GeneratedParametersTest
    void leavesNoRowForAMissingTitleOrDescription(
        @StringSource(values = {"Title", ""}) @WithNull String title,
        @StringSource(values = {"Details", ""}) @WithNull String description,
        @IntSource(values = {0, 1, 3}) int recordCount
    ) {
        XSSFSheet sheet = sheetOf(new AnnotatedReportConfiguration<>(Row.class) {
            @Override
            public String getReportTitle() {
                return title;
            }

            @Override
            public String getReportDescriptionDetail() {
                return description;
            }
        }, Collections.nCopies(recordCount, new Row("value")));

        List<String> heading = HEADINGS.get(List.of("Title".equals(title), "Details".equals(description)));
        int headerRow = heading.size() + 1;
        for (int row = 1; row < headerRow; row++) {
            assertThat(String.join("", rowTexts(sheet, row))).isEqualTo(heading.get(row - 1));
        }
        assertThat(text(sheet, "A" + headerRow)).isEqualTo("NAME");
        assertThat(table(sheet).getStartRowIndex()).isEqualTo(headerRow - 1);
        assertThat(table(sheet).getRowCount()).isEqualTo(Map.of(0, 2, 1, 2, 3, 4).get(recordCount));
    }

    @Report(sheetName = "Rows", title = "", description = "")
    record WithoutHeading(@ReportColumn String name) {
    }

    @Test
    void startsWithTheTableWhenTheAnnotationHasAnEmptyTitleAndDescription() {
        assertThat(area(table(sheetOf(WithoutHeading.class, new WithoutHeading("a"))))).isEqualTo("A1:A2");
    }

    @Report(sheetName = "Rows", title = "Title")
    record WithoutDescription(@ReportColumn String name) {
    }

    @Test
    void writesNoDescriptionRowWithoutADescription() {
        XSSFSheet sheet = sheetOf(WithoutDescription.class, new WithoutDescription("a"));

        assertThat(rowTexts(sheet, 1)).containsExactly("Title");
        assertThat(area(table(sheet))).isEqualTo("A3:A4");
    }
}
