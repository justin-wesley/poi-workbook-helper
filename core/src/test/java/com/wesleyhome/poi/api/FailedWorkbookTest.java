package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.util.DefaultTempFileCreationStrategy;
import org.apache.poi.util.TempFile;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.nio.file.Path;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class FailedWorkbookTest {

    @Test
    void leavesNoTemporaryFiles(@TempDir Path directory) {
        SheetGenerator generator = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM, "Report");
        generator.cell("A1").havingValue("a").mergeWithNextXCells(2);
        generator.cell("B1").havingValue("b").mergeWithNextXCells(2);

        TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()), () -> {
            assertThatIllegalStateException().isThrownBy(generator::createWorkbook);
            return null;
        });

        assertThat(directory).isEmptyDirectory();
    }

    @Test
    void leavesNoTemporaryFilesAfterAnError(@TempDir Path directory) {
        Error error = new StackOverflowError();
        Object value = new Object() {
            @Override
            public String toString() {
                throw error;
            }
        };
        CellGenerator cell = WorkbookGenerator.createSheet(WorkbookType.EXCEL_STREAM).nextCell().havingValue(value);

        TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()), () -> {
            assertThatThrownBy(cell::createWorkbook).isSameAs(error);
            return null;
        });

        assertThat(directory).isEmptyDirectory();
    }

    @ParameterizedTest
    @ValueSource(strings = {"http://x/a|b", "http://x/{a}", "C:\\My Docs\\a.txt"})
    void namesTheCellWithAnInvalidLink(String address) {
        SheetGenerator generator = WorkbookGenerator.createSheet("Report");
        generator.cell("B3").havingValue(new Link(address, "link"));

        assertThatIllegalArgumentException().isThrownBy(generator::createWorkbook)
            .withMessageContaining("Report").withMessageContaining("B3").withMessageContaining(address);
    }

    @ParameterizedTest
    @ValueSource(strings = {"Sheet1", "sheet1", "Report"})
    void addsNoSheetToTheGeneratorWhenThereIsNone(String sheetName) {
        WorkbookGenerator generator = WorkbookGenerator.createNewWorkbook();
        assertThat(generator.createWorkbook().getSheetName(0)).isEqualTo("Sheet1");
        assertThat(generator.createWorkbook().getNumberOfSheets()).isEqualTo(1);

        generator.sheet(sheetName).nextCell().havingValue("a");

        Workbook workbook = generator.createWorkbook();
        assertThat(workbook.getNumberOfSheets()).isEqualTo(1);
        assertThat(workbook.getSheetName(0)).isEqualTo(sheetName);
    }
}
