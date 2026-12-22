package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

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
    void rejectsTextThatIsNotACellName() {
        assertThatIllegalArgumentException()
            .isThrownBy(() -> CellNameHelper.convertToCell(null, "10A"))
            .withMessageContaining("10A");
    }
}
