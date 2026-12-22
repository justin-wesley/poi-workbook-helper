package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.ValuesFrom;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;

import java.io.IOException;
import java.util.List;
import java.util.function.UnaryOperator;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatCode;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;

/** Moving between workbook, sheets, rows and cells while generating. */
class NavigationTest {

    @ParameterizedTest
    @CsvSource({"EXCEL_BIN,xls", "EXCEL_OPEN,xlsx", "EXCEL_STREAM,xlsx"})
    void createsTheKindOfWorkbookAskedFor(WorkbookType type, String extension) throws IOException {
        Class<?> expected = switch (type) {
            case EXCEL_BIN -> HSSFWorkbook.class;
            case EXCEL_OPEN -> XSSFWorkbook.class;
            case EXCEL_STREAM -> SXSSFWorkbook.class;
        };
        CellGenerator cell = WorkbookGenerator.createNewWorkbook(type).sheet().nextCell();

        assertThat(type.getFileExtension()).isEqualTo(extension);
        assertThat(cell.getWorkbookType()).isEqualTo(type);
        try (Workbook workbook = cell.createWorkbook()) {
            assertThat(workbook).isInstanceOf(expected);
        }
    }

    @Test
    void createsSheetsWithOrWithoutANameAndType() {
        assertThat(onlySheet(WorkbookGenerator.createSheet())).isEqualTo("Sheet1");
        assertThat(onlySheet(WorkbookGenerator.createNewWorkbook().sheet())).isEqualTo("Sheet1");
        assertThat(onlySheet(WorkbookGenerator.createSheet("Named"))).isEqualTo("Named");
        assertThat(onlySheet(WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN))).isEqualTo("Sheet1");
        assertThat(onlySheet(WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Named"))).isEqualTo("Named");
        assertThat(onlySheet(WorkbookGenerator.createSheet().withSheetName("Renamed"))).isEqualTo("Renamed");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void createsAnEmptySheetWhenThereIsNone(WorkbookType type) {
        Workbook workbook = saveAndReopen(WorkbookGenerator.createNewWorkbook(type).createWorkbook());

        assertThat(workbook.getNumberOfSheets()).isEqualTo(1);
        assertThat(workbook.getSheetName(0)).isEqualTo("Sheet1");
        assertThat(workbook.getSheetAt(0).getPhysicalNumberOfRows()).isZero();
    }

    @Test
    void continuesAfterACellThatWasAddressedDirectly() {
        Sheet sheet = build(WorkbookGenerator.createSheet()
            .cell("C3").havingValue(1).nextCell().havingValue(2)
            .nextRow().cell(4).havingValue(3).nextCell().havingValue(4));

        assertThat(convertToCell(sheet, "C3").getNumericCellValue()).isEqualTo(1);
        assertThat(convertToCell(sheet, "D3").getNumericCellValue()).isEqualTo(2);
        assertThat(convertToCell(sheet, "E4").getNumericCellValue()).isEqualTo(3);
        assertThat(convertToCell(sheet, "F4").getNumericCellValue()).isEqualTo(4);
    }

    @Test
    void staysOnTheCurrentRowAfterASum() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.nextCell().havingValue(1)
            .nextRow().nextCell().havingValue(2)
            .nextRow().nextCell().sumOfPreviousXRows(2);

        assertThat(generator.rowNum()).isEqualTo(2);
        generator.nextCell().havingValue("total");
        Sheet sheet = build(generator);
        assertThat(convertToCell(sheet, "A3").getCellFormula()).isEqualTo("SUM(A1:A2)");
        assertThat(convertToCell(sheet, "B3").getStringCellValue()).isEqualTo("total");
    }

    @Test
    void returnsTheSameCellForTheSameAddress() {
        CellGenerator cell = WorkbookGenerator.createSheet().cell("B2");

        assertThat(cell.cell("B2")).isSameAs(cell);
        assertThat(cell.cell(1, 1)).isSameAs(cell);
        assertThat(cell.row(1).cell(1)).isSameAs(cell);
        assertThat(cell.cell()).isSameAs(cell);
        assertThat(cell.row().cell()).isSameAs(cell);
        assertThat(cell.sheet().cell()).isSameAs(cell);
        assertThat(cell.workbook().cell()).isSameAs(cell);
        assertThat(cell.workbook().cell(1, 1)).isSameAs(cell);
        assertThat(cell.workbook().row().cell()).isSameAs(cell);
        assertThat(cell.workbook().row(1).cell()).isSameAs(cell);
    }

    @Test
    void returnsItselfForItsOwnLevel() {
        CellGenerator cell = WorkbookGenerator.createSheet().cell("B2");

        assertThat(cell.row().row()).isSameAs(cell.row());
        assertThat(cell.sheet().sheet()).isSameAs(cell.sheet());
        assertThat(cell.workbook().workbook()).isSameAs(cell.workbook());
    }

    @Test
    void sharesOneStylerInTheWholeWorkbook() {
        CellGenerator cell = WorkbookGenerator.createSheet().cell("B2");

        for (WorkbookCreator generator : List.of(cell, cell.row(), cell.sheet(), cell.workbook())) {
            String style = generator.getClass().getSimpleName();
            generator.cellStyler().withBoldFont().as(style);
            assertThatCode(() -> cell.workbook().cellStyler().usingStyle(style)).doesNotThrowAnyException();
        }
    }

    @Test
    void reportsTheCurrentPositionAtEveryLevel() {
        CellGenerator cell = WorkbookGenerator.createSheet().cell("C5");

        for (var level : List.of(cell, cell.row(), cell.sheet(), cell.workbook())) {
            assertThat(level.rowNum()).isEqualTo(4);
            assertThat(level.columnNum()).isEqualTo(2);
        }
        assertThat(cell.cellAddress().formatAsString()).isEqualTo("C5");
        assertThat(cell.rangeAddress(9, 3)).isEqualTo(CellRangeAddress.valueOf("C5:D10"));
    }

    @Test
    void keepsTheCellWhenItsColumnIsSizedOrHidden() {
        CellGenerator cell = WorkbookGenerator.createSheet().cell("A1");
        cell.cell("B2");

        assertThat(cell.autosize()).isSameAs(cell);
        assertThat(cell.hide()).isSameAs(cell);
    }

    @Test
    void movesOnFromTheWorkbook() {
        WorkbookGenerator generator = WorkbookGenerator.createNewWorkbook();
        generator.sheet("Data");
        generator.nextRow();
        generator.nextCell().havingValue("a");
        generator.nextCell().havingValue("b");
        generator.nextRow().nextCell().havingValue("c");

        Sheet sheet = build(generator.sheet());
        assertThat(convertToCell(sheet, "B1").getStringCellValue()).isEqualTo("b");
        assertThat(convertToCell(sheet, "A2").getStringCellValue()).isEqualTo("c");
    }

    record Step(String name, UnaryOperator<WorkbookCreator> move, String expectedCell) {
        @Override
        public String toString() {
            return name;
        }
    }

    static List<Step> firstSteps() {
        return List.of(
            new Step("nextRow", WorkbookCreator::nextRow, "A1"),
            new Step("row", WorkbookCreator::row, "A1"),
            new Step("row(2)", workbook -> workbook.row(2), "A3"),
            new Step("nextCell", WorkbookCreator::nextCell, "A1"),
            new Step("cell", WorkbookCreator::cell, "A1"),
            new Step("cell(1, 2)", workbook -> workbook.cell(1, 2), "C2"),
            new Step("cell(B3)", workbook -> workbook.cell("B3"), "B3"),
            new Step("startTable", WorkbookCreator::startTable, "A1"));
    }

    @GeneratedParametersTest
    void createsTheFirstSheetWhenItIsNeeded(@ValuesFrom("firstSteps") Step step) {
        CellGenerator cell = step.move().apply(WorkbookGenerator.createNewWorkbook()).cell().havingValue("first");

        assertThat(cell.cellAddress()).hasToString(step.expectedCell());
        assertThat(cell.sheet()).hasToString("Sheet1");
    }

    @Test
    void hasNoPositionBeforeTheFirstRowOrCell() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        assertThatIllegalStateException().isThrownBy(workbook::rowNum).withMessageContaining("no current row");
        assertThatIllegalStateException().isThrownBy(workbook::columnNum).withMessageContaining("no current cell");
        assertThat(workbook).hasToString("");

        SheetGenerator sheet = workbook.sheet();
        assertThatIllegalStateException().isThrownBy(sheet::rowNum).withMessageContaining("no current row");
        assertThatIllegalStateException().isThrownBy(sheet::columnNum).withMessageContaining("no current cell");

        RowGenerator row = sheet.nextRow();
        assertThat(sheet.rowNum()).isZero();
        assertThatIllegalStateException().isThrownBy(row::columnNum).withMessageContaining("no current cell in row 1 ");
    }
    @Test
    void switchesBetweenSheetsFromAnyLevel() {
        CellGenerator cell = WorkbookGenerator.createSheet("One").nextCell().havingValue(1);
        cell.sheet("Two").nextCell().havingValue(2);
        cell.row().sheet("One").nextCell().havingValue(11);
        cell.sheet().sheet("Two").nextCell().havingValue(22);

        Workbook workbook = saveAndReopen(cell.createWorkbook());
        assertThat(workbook.getNumberOfSheets()).isEqualTo(2);
        assertThat(convertToCell(workbook.getSheet("One"), "B1").getNumericCellValue()).isEqualTo(11);
        assertThat(convertToCell(workbook.getSheet("Two"), "B1").getNumericCellValue()).isEqualTo(22);
    }

    @Test
    void addressesColumnsUpToTheLastOne() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cell("AAA1").havingValue("AAA");
        generator.cell("xfd1048576").havingValue("last");

        Sheet sheet = build(generator);
        assertThat(sheet.getRow(0).getCell(702).getStringCellValue()).isEqualTo("AAA");
        assertThat(sheet.getRow(1048575).getCell(16383).getStringCellValue()).isEqualTo("last");
    }

    @Test
    void describesItselfByItsContent() {
        CellGenerator cell = WorkbookGenerator.createSheet("Data").nextCell().havingValue("a")
            .nextCell().havingValue("b");

        assertThat(cell).hasToString("[B1]->b");
        assertThat(cell.row()).hasToString("[A1]->a,[B1]->b");
        assertThat(cell.sheet()).hasToString("Data");
        assertThat(cell.workbook()).hasToString("Data");
    }

    private static Sheet build(WorkbookCreator generator) {
        return saveAndReopen(generator.createWorkbook()).getSheetAt(0);
    }

    private static String onlySheet(SheetGenerator generator) {
        Workbook workbook = saveAndReopen(generator.createWorkbook());
        assertThat(workbook.getNumberOfSheets()).isEqualTo(1);
        return workbook.getSheetName(0);
    }
}
