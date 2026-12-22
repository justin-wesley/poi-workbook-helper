package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.Hyperlink;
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

    @ParameterizedTest
    @ValueSource(strings = {"http://x/a|b", "http://x/{a}", "C:\\My Docs\\a.txt"})
    void namesTheCellWithAnInvalidLink(String address) {
        SheetGenerator generator = WorkbookGenerator.createSheet("Report");
        generator.cell("B3").havingValue(new Hyperlink(address, "link"));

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
