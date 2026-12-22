package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.creator.WorkbookCreator;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;

import java.util.List;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

/** The generate... and applyIf methods, which take functions instead of a chain of calls. */
class GenerateTest {

    @Test
    void generatesASheetForEachValue() {
        Workbook workbook = saveAndReopen(WorkbookGenerator.createNewWorkbook()
            .generateSheets(List.of("North", "South"),
                (generator, region) -> generator.sheet(region).nextCell().havingValue(region))
            .createWorkbook());

        assertThat(workbook.getNumberOfSheets()).isEqualTo(2);
        assertThat(text(workbook.getSheet("North"), "A1")).isEqualTo("North");
        assertThat(text(workbook.getSheet("South"), "A1")).isEqualTo("South");
    }

    @Test
    void generatesPartsOfASheet() {
        Sheet sheet = build(WorkbookGenerator.createSheet()
            .generateSheet(generator -> generator.withSheetName("Data"))
            .generateRow(row -> row.height(40))
            .generateCell(cell -> cell.havingValue("title")));

        assertThat(sheet.getSheetName()).isEqualTo("Data");
        assertThat(sheet.getRow(0).getHeightInPoints()).isEqualTo(40);
        assertThat(text(sheet, "A1")).isEqualTo("title");
    }

    @Test
    void generatesPartsOfARow() {
        Sheet sheet = build(WorkbookGenerator.createSheet().nextRow()
            .generateRow(row -> row.withStartColumn(1))
            .generateCell(cell -> cell.havingValue("first"))
            .nextRow().generateRows(List.of("x", "y"),
                (row, value) -> row.generateCell(cell -> cell.havingValue(value))));

        assertThat(text(sheet, "B1")).isEqualTo("first");
        assertThat(text(sheet, "A2")).isEqualTo("x");
        assertThat(text(sheet, "A3")).isEqualTo("y");
    }

    @Test
    void generatesCellsFromACell() {
        Sheet sheet = build(WorkbookGenerator.createSheet().nextCell()
            .generateCell(cell -> cell.havingValue("first"))
            .nextCell().generateCells(List.of("a", "b"), CellGenerator::havingValue)
            .nextCell().generateCells(new String[]{"c", "d"}, CellGenerator::havingValue).sheet());

        assertThat(sheet.getRow(0)).extracting(cell -> cell.getStringCellValue())
            .containsExactly("first", "a", "b", "c", "d");
    }

    @Test
    void appliesToACellOnlyWhenTheConditionHolds() {
        CellGenerator cell = WorkbookGenerator.createSheet().nextCell().havingValue("unchanged");

        cell.applyIf(false, c -> c.havingValue("wrong")).applyIf(c -> !c.hasValue(), c -> c.havingValue("wrong"));
        assertThat(cell.applyIf(false, CellGenerator::nextCell)).isSameAs(cell);
        assertThat(cell.applyIf(c -> false, CellGenerator::nextCell)).isSameAs(cell);
        assertThat(text(build(cell.sheet()), "A1")).isEqualTo("unchanged");

        cell.applyIf(true, c -> c.havingValue("first")).applyIf(CellGenerator::hasValue, c -> c.nextCell().havingValue("second"));
        Sheet sheet = build(cell.sheet());
        assertThat(text(sheet, "A1")).isEqualTo("first");
        assertThat(text(sheet, "B1")).isEqualTo("second");
    }

    private static Sheet build(WorkbookCreator generator) {
        return saveAndReopen(generator.createWorkbook()).getSheetAt(0);
    }

    private static String text(Sheet sheet, String cell) {
        return convertToCell(sheet, cell).getStringCellValue();
    }
}
