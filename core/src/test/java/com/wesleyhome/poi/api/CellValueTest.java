package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.Hyperlink;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.MethodSource;

import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.TimeZone;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.junit.jupiter.params.provider.Arguments.arguments;

class CellValueTest {

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void writesEachKindOfValueInEveryFormat(WorkbookType type) {
        LocalDate date = LocalDate.of(2026, 1, 15);
        LocalDateTime dateTime = LocalDateTime.of(2026, 1, 15, 13, 45);

        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet(type, "Values")
            .nextCell().havingValue("text")
            .nextCell().havingValue(42)
            .nextCell().havingValue(12.5)
            .nextCell().havingValue(true)
            .nextCell().havingValue(date).withDateFormat()
            .nextCell().havingValue(dateTime).withDateTimeFormat()
            .nextCell().withFormula("B1*%d", 2)
            .nextCell()
            .nextCell().havingValue(new Hyperlink("https://example.com/a", "a link"))
            .createWorkbook()).getSheet("Values");

        assertThat(convertToCell(sheet, "A1").getStringCellValue()).isEqualTo("text");
        assertThat(convertToCell(sheet, "B1").getNumericCellValue()).isEqualTo(42);
        assertThat(convertToCell(sheet, "C1").getNumericCellValue()).isEqualTo(12.5);
        assertThat(convertToCell(sheet, "D1").getBooleanCellValue()).isTrue();
        assertThat(convertToCell(sheet, "E1").getLocalDateTimeCellValue()).isEqualTo(date.atStartOfDay());
        assertThat(convertToCell(sheet, "F1").getLocalDateTimeCellValue()).isEqualTo(dateTime);
        assertThat(convertToCell(sheet, "G1").getCellFormula()).isEqualTo("B1*2");
        assertThat(convertToCell(sheet, "H1").getCellType()).isEqualTo(CellType.BLANK);
        Cell link = convertToCell(sheet, "I1");
        assertThat(link.getStringCellValue()).isEqualTo("a link");
        assertThat(link.getHyperlink().getAddress()).isEqualTo("https://example.com/a");
    }

    @Test
    void sumsTheRowsAbove() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(1)
            .nextRow().nextCell().havingValue(2)
            .nextRow().nextCell().havingValue(3)
            .nextRow().nextCell().sumOfPreviousXRows(3)
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "A4").getCellFormula()).isEqualTo("SUM(A1:A3)");
    }

    static Stream<Arguments> valuesThatDoNotFit() {
        return Stream.of(
            arguments(1, 1.5),
            arguments(1.5, "text"),
            arguments(true, 1),
            arguments(LocalDate.of(2026, 1, 15), "not a date"),
            arguments(LocalDateTime.of(2026, 1, 15, 13, 45), LocalDate.of(2026, 1, 15)),
            arguments(new Hyperlink("https://example.com", "a link"), "https://example.com"));
    }

    @ParameterizedTest
    @MethodSource("valuesThatDoNotFit")
    void rejectsAValueThatDoesNotFitTheCellsType(Object first, Object second) {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell().havingValue(first);

        assertThatIllegalArgumentException().isThrownBy(() -> cell.havingValue(second));
    }

    @Test
    void takesAFormulaWithoutArgumentsAsItIs() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(200)
            .nextCell().withFormula("A1*10%")
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "B1").getCellFormula()).isEqualTo("A1*10%");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void keepsALocalTimeThatTheDefaultTimeZoneSkips(WorkbookType type) {
        TimeZone original = TimeZone.getDefault();
        TimeZone.setDefault(TimeZone.getTimeZone("America/New_York"));
        try {
            LocalDateTime skipped = LocalDateTime.of(2026, 3, 8, 2, 30);
            Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet(type)
                .nextCell().havingValue(skipped)
                .nextCell().havingValue(skipped.toLocalDate())
                .createWorkbook()).getSheetAt(0);

            assertThat(convertToCell(sheet, "A1").getLocalDateTimeCellValue()).isEqualTo(skipped);
            assertThat(convertToCell(sheet, "B1").getLocalDateTimeCellValue())
                .isEqualTo(skipped.toLocalDate().atStartOfDay());
        } finally {
            TimeZone.setDefault(original);
        }
    }

    @Test
    void writesOldStyleDates() {
        LocalDateTime dateTime = LocalDateTime.of(2026, 1, 15, 13, 45);
        Timestamp timestamp = Timestamp.valueOf(dateTime);
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(java.sql.Date.valueOf(dateTime.toLocalDate()))
            .nextCell().havingValue(timestamp)
            .nextCell().havingValue(new java.util.Date(timestamp.getTime()))
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "A1").getLocalDateTimeCellValue())
            .isEqualTo(dateTime.toLocalDate().atStartOfDay());
        assertThat(convertToCell(sheet, "B1").getLocalDateTimeCellValue()).isEqualTo(dateTime);
        assertThat(convertToCell(sheet, "C1").getLocalDateTimeCellValue()).isEqualTo(dateTime);
    }

    @Test
    void acceptsAnotherValueOfTheSameKind() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(1).havingValue(2)
            .nextCell().havingValue(1.5).havingValue(2.5)
            .nextCell().havingValue(true).havingValue("false")
            .nextCell().havingValue("a").havingValue("b")
            .nextCell().havingValue(LocalDate.of(2026, 1, 1)).havingValue(LocalDate.of(2026, 1, 2))
            .nextCell().havingValue(LocalDateTime.of(2026, 1, 1, 1, 0)).havingValue(LocalDateTime.of(2026, 1, 1, 2, 0))
            .nextCell().havingValue(new Hyperlink("https://example.com/a", "a"))
            .havingValue(new Hyperlink("https://example.com/b c", "b"))
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "A1").getNumericCellValue()).isEqualTo(2);
        assertThat(convertToCell(sheet, "B1").getNumericCellValue()).isEqualTo(2.5);
        assertThat(convertToCell(sheet, "C1").getBooleanCellValue()).isFalse();
        assertThat(convertToCell(sheet, "D1").getStringCellValue()).isEqualTo("b");
        assertThat(convertToCell(sheet, "E1").getLocalDateTimeCellValue()).isEqualTo("2026-01-02T00:00:00");
        assertThat(convertToCell(sheet, "F1").getLocalDateTimeCellValue()).isEqualTo("2026-01-01T02:00:00");
        assertThat(convertToCell(sheet, "G1").getHyperlink().getAddress()).isEqualTo("https://example.com/b+c");
    }
}
