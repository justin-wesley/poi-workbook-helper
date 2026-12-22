package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.CellGenerator;
import com.wesleyhome.poi.api.TotalsRowFunction;
import com.wesleyhome.poi.api.WorkbookGenerator;
import com.wesleyhome.poi.api.report.annotations.CalculatedColumn;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import java.time.LocalDate;
import java.util.List;
import java.util.SortedSet;
import java.util.TreeSet;

import static com.wesleyhome.poi.api.report.ReportSheets.format;
import static com.wesleyhome.poi.api.report.ReportSheets.sheetOf;
import static com.wesleyhome.poi.api.report.ReportSheets.text;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class ReportNumberFormatTest {

    @Report(sheetName = "Parcels")
    @CalculatedColumn(header = "PRICE", formula = "[@WEIGHT]*2", numberFormat = "0.00 \"EUR\"", totalFunction = TotalsRowFunction.SUM)
    record Parcel(
        @ReportColumn(numberFormat = "0.0 \"kg\"", totalFunction = TotalsRowFunction.SUM) double weight,
        @ReportColumn(numberFormat = "yyyy-mm-dd") LocalDate sent,
        @ReportColumn(columnType = ColumnType.CURRENCY, numberFormat = "[$€] 0.00") Double insured,
        @ReportColumn int number
    ) {
    }

    @Test
    void replacesTheFormatOfTheType() {
        XSSFSheet sheet = sheetOf(Parcel.class, new Parcel(1.5, LocalDate.of(2026, 1, 5), 20.0, 7), new Parcel(2, null, null, 8));

        assertThat(text(sheet, "A4")).isEqualTo("1.5 kg");
        assertThat(text(sheet, "B4")).isEqualTo("2026-01-05");
        assertThat(format(sheet, "C4")).isEqualTo("[$€] 0.00");
        assertThat(format(sheet, "C5")).isEqualTo("[$€] 0.00");
        assertThat(format(sheet, "D4")).isEqualTo("0");
        assertThat(format(sheet, "E4")).isEqualTo("0.00 \"EUR\"");
        assertThat(format(sheet, "A6")).isEqualTo("0.0 \"kg\"");
        assertThat(format(sheet, "E6")).isEqualTo("0.00 \"EUR\"");
    }

    private record Coded(ColumnType getColumnType, String getNumberFormat) implements ColumnConfiguration<Parcel> {
        @Override
        public boolean isDisplayed() {
            return true;
        }

        @Override
        public String getColumnHeader() {
            return "Weight";
        }

        @Override
        public Object getColumnValue(Parcel parcel) {
            return parcel.weight();
        }

        @Override
        public String getColumn() {
            return "A";
        }

        @Override
        public String getPropertyName() {
            return "weight";
        }
    }

    @GeneratedParametersTest
    void worksWithEveryType(ColumnType columnType) {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell();
        new AnnotatedReportConfiguration<>(Parcel.class).applyStyleAndValueToCell(cell, new Coded(columnType, "0.0 \"kg\""), null);

        assertThat(cell.createWorkbook().getSheetAt(0).getRow(0).getCell(0).getCellStyle().getDataFormatString()).isEqualTo("0.0 \"kg\"");
    }

    private static ReportConfiguration<Parcel> withColumn(ColumnConfiguration<Parcel> column) {
        return new AnnotatedReportConfiguration<>(Parcel.class) {
            @Override
            protected SortedSet<ColumnConfiguration<Parcel>> initializeColumns() {
                return new TreeSet<>(List.of(column));
            }
        };
    }

    @Test
    void failsBeforeAnythingIsWritten() {
        ReportGenerator generator = ReportGenerator.createNewWorkbook();

        assertThatIllegalArgumentException().isThrownBy(() -> generator.applyReport(List.of(), withColumn(new Coded(ColumnType.DERIVED, "0 days"))))
            .withMessage("The number format '0 days' of the column 'weight' has the letter d next to digits, where it stands for a part of a date or time. "
                + "Put text in quotes, as in 0 \"kg\"");
        generator.applyReport(List.of(new Parcel(1, null, null, 1)), withColumn(new Coded(ColumnType.DERIVED, null)));
        XSSFSheet sheet = ReportSheets.generate(generator).getSheetAt(0);
        assertThat(sheet.getTables()).hasSize(1);
        assertThat(format(sheet, "A4")).isEqualTo("#,##0.00");
    }
}
