package com.wesleyhome.poi.api;

import org.apache.poi.ss.util.PaneInformation;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class FrozenPanesTest {

    private static void assertFrozen(Sheet sheet, int rows, int columns) {
        PaneInformation pane = sheet.getPaneInformation();
        assertThat(pane.isFreezePane()).isTrue();
        assertThat(pane.getHorizontalSplitPosition()).isEqualTo((short) rows);
        assertThat(pane.getVerticalSplitPosition()).isEqualTo((short) columns);
        // Where the part that scrolls starts.
        assertThat(pane.getHorizontalSplitTopRow()).isEqualTo((short) rows);
        assertThat(pane.getVerticalSplitLeftColumn()).isEqualTo((short) columns);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void keepRowsAndColumnsInAnyOrder(WorkbookType type) {
        WorkbookGenerator generator = WorkbookGenerator.createNewWorkbook(type);
        generator.sheet("Rows").withFrozenRows(2).cell("A1").havingValue(1);
        generator.sheet("Columns").cell("A1").havingValue(1).sheet().withFrozenColumns(3);
        generator.sheet("Both").withFrozenRows(2).withFrozenColumns(1);
        generator.sheet("Both, columns first").withFrozenColumns(1).withFrozenRows(2);
        generator.sheet("None");

        for (int i = 0; i < 2; i++) {
            Workbook workbook = saveAndReopen(generator.createWorkbook());
            assertFrozen(workbook.getSheet("Rows"), 2, 0);
            assertFrozen(workbook.getSheet("Columns"), 0, 3);
            assertFrozen(workbook.getSheet("Both"), 2, 1);
            assertFrozen(workbook.getSheet("Both, columns first"), 2, 1);
            assertThat(workbook.getSheet("None").getPaneInformation()).isNull();
        }
    }

    @Test
    void useTheLastNumber() {
        SheetGenerator sheet = WorkbookGenerator.createSheet().withFrozenRows(2).withFrozenColumns(2).withFrozenRows(1);

        assertFrozen(sheet.createWorkbook().getSheetAt(0), 1, 2);
        assertThat(sheet.withFrozenRows(0).withFrozenColumns(0).createWorkbook().getSheetAt(0).getPaneInformation()).isNull();
    }

    @ParameterizedTest
    @CsvSource({
        "EXCEL_OPEN,   1048575, 16383",
        "EXCEL_STREAM, 1048575, 16383",
        "EXCEL_BIN,    32767,   255"
    })
    void leaveOneRowAndColumnToScroll(WorkbookType type, int maxRows, int maxColumns) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data").withFrozenRows(maxRows).withFrozenColumns(maxColumns);

        PaneInformation pane = saveAndReopen(sheet.createWorkbook()).getSheetAt(0).getPaneInformation();
        assertThat(pane.isFreezePane()).isTrue();
        // POI gives the number of an .xlsx file as a short, too.
        assertThat(Short.toUnsignedInt(pane.getHorizontalSplitPosition())).isEqualTo(maxRows & 0xFFFF);
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withFrozenRows(maxRows + 1))
            .withMessage("Cannot freeze %d rows: a sheet of %s can have 0 to %d frozen rows", maxRows + 1, type, maxRows);
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withFrozenColumns(maxColumns + 1))
            .withMessage("Cannot freeze %d columns: a sheet of %s can have 0 to %d frozen columns", maxColumns + 1, type, maxColumns);
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withFrozenRows(-1));
        assertThatIllegalArgumentException().isThrownBy(() -> sheet.withFrozenColumns(-1));
    }
}
