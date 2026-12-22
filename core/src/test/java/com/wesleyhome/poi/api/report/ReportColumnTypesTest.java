package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.Hyperlink;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.Date;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.junit.jupiter.params.provider.Arguments.arguments;

class ReportColumnTypesTest {

    private static final LocalDateTime MOMENT = LocalDateTime.of(2026, 1, 15, 13, 45);

    @Report(sheetName = "Types")
    record Typed(
        @ReportColumn(columnType = ColumnType.CURRENCY) Double currency,
        @ReportColumn(columnType = ColumnType.ACCOUNTING) Double accounting,
        @ReportColumn(columnType = ColumnType.FRACTION) Double fraction,
        @ReportColumn(columnType = ColumnType.SCI_NOTATION) Double scientific,
        @ReportColumn(columnType = ColumnType.INTEGER) Integer integer,
        @ReportColumn(columnType = ColumnType.DECIMAL) Double decimal,
        @ReportColumn(columnType = ColumnType.DATE) LocalDate date,
        @ReportColumn(columnType = ColumnType.TIMESTAMP) LocalDateTime timestamp,
        @ReportColumn(columnType = ColumnType.ZIP) Integer zip,
        @ReportColumn(columnType = ColumnType.TEXT) String text,
        @ReportColumn(columnType = ColumnType.BOOLEAN) Boolean bool
    ) {
    }

    private final XSSFSheet typed = sheetOf(Typed.class,
        new Typed(1234.0, 1234.5, 0.75, 12345.0, 7, 1234.5, MOMENT.toLocalDate(), MOMENT, 123456789, "plain", true),
        new Typed(null, null, null, null, null, null, null, null, null, null, null));

    @Test
    void formatsMoney() {
        assertThat(format(typed, "A4")).isEqualTo("\"$\"#,##0_);(\"$\"#,##0)");
        assertThat(text(typed, "A4").trim()).isEqualTo("$1,234");
        assertThat(format(typed, "B4"))
            .isEqualTo("_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)");
    }

    @Test
    void formatsFractionsAndScientificNotation() {
        assertThat(format(typed, "C4")).isEqualTo("# ?/?");
        assertThat(text(typed, "C4").trim()).isEqualTo("3/4");
        assertThat(format(typed, "D4")).isEqualTo("0.00E+00");
        assertThat(text(typed, "D4")).isEqualTo("1.23E+04");
    }

    @Test
    void formatsNumbersDatesAndZipCodes() {
        assertThat(text(typed, "E4")).isEqualTo("7");
        assertThat(text(typed, "F4")).isEqualTo("1,234.50");
        assertThat(format(typed, "G4")).isEqualTo("m/d/yy");
        assertThat(cell(typed, "G4").getLocalDateTimeCellValue()).isEqualTo(MOMENT.toLocalDate().atStartOfDay());
        assertThat(format(typed, "H4")).isEqualTo("m/d/yy h:mm AM/PM");
        assertThat(cell(typed, "H4").getLocalDateTimeCellValue()).isEqualTo(MOMENT);
        assertThat(text(typed, "I4")).isEqualTo("12345-6789");
    }

    @Test
    void writesTextAndBooleansWithoutANumberFormat() {
        assertThat(cell(typed, "J4").getStringCellValue()).isEqualTo("plain");
        assertThat(format(typed, "J4")).isEqualTo("General");
        assertThat(cell(typed, "K4").getBooleanCellValue()).isTrue();
        assertThat(format(typed, "K4")).isEqualTo("General");
    }

    @Test
    void writesNullsAsBlankCellsOfEveryType() {
        assertThat(typed.getRow(4).cellIterator()).toIterable().hasSize(11)
            .allSatisfy(cell -> assertThat(cell.getCellType()).isEqualTo(CellType.BLANK));
    }

    @Report(sheetName = "Formulas")
    record Calculated(@ReportColumn(columnType = ColumnType.FORMULA) String total) {
    }

    @Test
    void writesFormulaColumnsAsFormulas() {
        XSSFSheet sheet = sheetOf(Calculated.class, new Calculated("SUM(2,3)*4"), new Calculated(null));

        assertThat(cell(sheet, "A4").getCellType()).isEqualTo(CellType.FORMULA);
        assertThat(cell(sheet, "A4").getCellFormula()).isEqualTo("SUM(2,3)*4");
        assertThat(sheet.getWorkbook().getCreationHelper().createFormulaEvaluator()
            .evaluate(cell(sheet, "A4")).getNumberValue()).isEqualTo(20);
        assertThat(cell(sheet, "A5").getCellType()).isEqualTo(CellType.BLANK);
    }

    @Report(sheetName = "Derived")
    record Derived(@ReportColumn Object value) {
    }

    static Stream<Arguments> derivedFormats() {
        return Stream.of(
            arguments(1234, "0"),
            arguments(1234L, "0"),
            arguments((short) 1234, "0"),
            arguments((byte) 12, "0"),
            arguments(BigInteger.valueOf(1234), "0"),
            arguments(1234.5, "#,##0.00"),
            arguments(1234.5f, "#,##0.00"),
            arguments(new BigDecimal("1234.5"), "#,##0.00"),
            arguments(MOMENT.toLocalDate(), "m/d/yy"),
            arguments(new Date(0), "m/d/yy"),
            arguments(MOMENT, "m/d/yy h:mm AM/PM"),
            arguments(Timestamp.valueOf(MOMENT), "m/d/yy h:mm AM/PM"),
            arguments(true, "General"),
            arguments("words", "General"));
    }

    @ParameterizedTest
    @MethodSource("derivedFormats")
    void derivesTheFormatFromTheValue(Object value, String format) {
        assertThat(format(sheetOf(Derived.class, new Derived(value)), "A4")).isEqualTo(format);
    }

    @Test
    void stylesDerivedHyperlinksAsLinks() {
        XSSFSheet sheet = sheetOf(Derived.class, new Derived(new Hyperlink("https://example.com/a", "A")));

        assertThat(cell(sheet, "A4").getHyperlink().getAddress()).isEqualTo("https://example.com/a");
        assertThat(text(sheet, "A4")).isEqualTo("A");
        assertThat(font(sheet, "A4").getUnderline()).isEqualTo(Font.U_SINGLE);
    }
}
