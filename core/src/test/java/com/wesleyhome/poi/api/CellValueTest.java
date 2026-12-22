package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.Hyperlink;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.time.LocalDate;
import java.time.LocalDateTime;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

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

    @Test
    void rejectsAValueThatDoesNotFitTheCellsType() {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell().havingValue(LocalDate.of(2026, 1, 15));

        assertThatIllegalArgumentException().isThrownBy(() -> cell.havingValue("not a date"));
    }
}
