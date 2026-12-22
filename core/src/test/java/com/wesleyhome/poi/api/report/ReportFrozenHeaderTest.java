package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import org.apache.poi.ss.util.PaneInformation;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.util.List;

import static com.wesleyhome.poi.api.report.ReportSheets.generate;
import static com.wesleyhome.poi.api.report.ReportSheets.sheetOf;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class ReportFrozenHeaderTest {

    @Report(sheetName = "Orders", freezeHeader = true)
    record Frozen(int number) {
    }

    @Report(sheetName = "ORDERS")
    record Plain(int number) {
    }

    private static ReportConfiguration<Frozen> frozen(String title, String description) {
        return new AnnotatedReportConfiguration<>(Frozen.class) {
            @Override
            public String getReportTitle() {
                return title;
            }

            @Override
            public String getReportDescriptionDetail() {
                return description;
            }
        };
    }

    @ParameterizedTest
    @CsvSource({
        ",       ,            1",
        "Orders, ,            3",
        ",       In January,  3",
        "Orders, In January,  4"
    })
    void isFrozenWithTheHeadingAboveIt(String title, String description, int rows) {
        PaneInformation pane = sheetOf(frozen(title, description), List.of(new Frozen(1))).getPaneInformation();

        assertThat(pane.isFreezePane()).isTrue();
        assertThat(pane.getHorizontalSplitPosition()).isEqualTo((short) rows);
        assertThat(pane.getVerticalSplitPosition()).isZero();
    }

    @Test
    void isNotFrozenByDefault() {
        assertThat(sheetOf(Plain.class, new Plain(1)).getPaneInformation()).isNull();
    }

    @Test
    void isFrozenForTheFirstReportOfEachSheet() {
        XSSFWorkbook workbook = generate(ReportGenerator.createReport(List.of(new Frozen(1)), Frozen.class)
            .applyReport(List.of(new Plain(1)), Plain.class)
            .applyReport(List.of(new Frozen(1)), new AnnotatedReportConfiguration<>(Frozen.class) {
                @Override
                public String getReportSheetName() {
                    return "Others";
                }
            }));

        assertThat(workbook.getSheet("Orders").getPaneInformation().getHorizontalSplitPosition()).isEqualTo((short) 3);
        assertThat(workbook.getSheet("Others").getPaneInformation().getHorizontalSplitPosition()).isEqualTo((short) 3);
    }

    /** Excel can only freeze everything above a row, which would be the whole first report. */
    @Test
    void cannotBeFrozenBelowAnotherReport() {
        ReportGenerator generator = ReportGenerator.createReport(List.of(new Plain(1)), Plain.class);

        assertThatIllegalArgumentException().isThrownBy(() -> generator.applyReport(List.of(new Frozen(1)), Frozen.class))
            .withMessage("The header of the report on sheet 'Orders' cannot be frozen, because there are rows above the report. "
                + "Write it first or to another sheet, or freeze the rows of the sheet with withFrozenRows");
        assertThat(generate(generator).getSheetAt(0).getTables()).hasSize(1);
    }
}
