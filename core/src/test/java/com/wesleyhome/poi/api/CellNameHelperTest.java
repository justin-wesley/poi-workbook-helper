package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class CellNameHelperTest {

    @Test
    void findsTheCellWhateverTheCase() throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet();
            Cell cell = sheet.createRow(9999).createCell(CellReference.convertColStringToIndex("AA"));

            assertThat(CellNameHelper.convertToCell(sheet, "aa10000")).isSameAs(cell);
            assertThat(CellNameHelper.convertToCell(sheet, "AA10000")).isSameAs(cell);
        }
    }

    @Test
    void findsTheLastCellOfASheet() throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet();
            Cell cell = sheet.createRow(1048575).createCell(16383);

            assertThat(CellNameHelper.convertToCell(sheet, "XFD1048576")).isSameAs(cell);
        }
    }

    @Test
    void ignoresLeadingZerosOfTheRow() {
        SheetGenerator generator = WorkbookGenerator.createSheet();

        assertThat(generator.cell("A01")).isSameAs(generator.cell("A1"));
        assertThat(generator.cell("B0000000010")).isSameAs(generator.cell("B10"));
    }

    @Test
    void returnsNullForACellOrRowThatDoesNotExist() throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet();
            sheet.createRow(0).createCell(0);

            assertThat(CellNameHelper.convertToCell(sheet, "B1")).isNull();
            assertThat(CellNameHelper.convertToCell(sheet, "A2")).isNull();
        }
    }

    @ParameterizedTest
    @ValueSource(strings = {"", "A", "1", "10A", "A1 ", "A-1", "A0", "A00", "AAAA1", "XFE1", "ZZZ1", "A1048577",
        "A9999999", "A99999999999999999999"})
    void rejectsTextThatIsNotACellName(String name) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet();

            assertThatIllegalArgumentException()
                .isThrownBy(() -> CellNameHelper.convertToCell(sheet, name))
                .withMessage(name + " is not a valid Cell Reference Name");
            assertThatIllegalArgumentException()
                .isThrownBy(() -> WorkbookGenerator.createSheet().cell(name))
                .withMessage(name + " is not a valid Cell Reference Name");
        }
    }
}
