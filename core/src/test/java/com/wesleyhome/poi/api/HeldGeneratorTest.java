package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.util.List;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;

/** Sheets, rows and cells that are kept in a variable while the generator moves on to other ones. */
class HeldGeneratorTest {

    private static final TableConfiguration TABLE =
        DefaultTableConfiguration.builder().tableStyle(TableStyle.TABLE_STYLE_MEDIUM_2).build();

    @Test
    void sheetsKeepTheirOwnTables() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        SheetGenerator one = workbook.sheet("One");
        SheetGenerator two = workbook.sheet("Two");
        for (SheetGenerator sheet : List.of(one, two)) {
            sheet.startTable().havingValue("Header of " + sheet);
            sheet.nextRow().nextCell().havingValue(1);
            assertThat(sheet.endTable(TABLE)).isSameAs(sheet.cell("A2"));
        }

        XSSFWorkbook result = build(workbook);
        for (String name : List.of("One", "Two")) {
            assertThat(result.getSheet(name).getTables()).singleElement().satisfies(table -> {
                assertThat(table.getArea().formatAsString()).isEqualTo("A1:A2");
                assertThat(table.getColumns()).extracting(c -> c.getName()).containsExactly("Header of " + name);
            });
        }
    }

    @Test
    void cellsStartAndEndATableWhereTheyAre() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        CellGenerator start = sheet.cell("A1").havingValue("Header");
        CellGenerator end = sheet.cell("A3").havingValue(1);
        sheet.cell("D9").havingValue("elsewhere");

        assertThat(start.startTable()).isSameAs(start);
        sheet.sheet("Other").nextCell().havingValue("visited");
        assertThat(end.endTable(TABLE)).isSameAs(end);

        assertThat(build(sheet.workbook()).getSheetAt(0).getTables()).singleElement()
            .satisfies(table -> assertThat(table.getArea().formatAsString()).isEqualTo("A1:A3"));
    }

    @Test
    void rowsStartAndEndATableAtTheirCurrentCell() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        RowGenerator header = sheet.nextRow();
        RowGenerator body = sheet.nextRow();
        header.nextCell().havingValue("Header");
        body.nextCell().havingValue(1);
        sheet.row(7).nextCell().havingValue("elsewhere");

        assertThat(header.startTable()).isSameAs(sheet.cell("A1"));
        assertThat(body.endTable(TABLE)).isSameAs(sheet.cell("A2"));

        assertThat(build(sheet.workbook()).getSheetAt(0).getTables().get(0).getArea().formatAsString())
            .isEqualTo("A1:A2");
    }

    @Test
    void rowsDoNotGetACellWhenATableCannotEndThere() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("One");
        RowGenerator other = sheet.sheet("Two").nextRow();
        sheet.startTable();

        assertThatIllegalStateException().isThrownBy(() -> other.endTable(TABLE)).withMessageContaining("Two");
        assertThat(other.nextCell().columnNum()).isZero();
    }

    @Test
    void workbooksUseTheirCurrentSheet() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("One").nextCell().havingValue("one");
        workbook.sheet("Two").nextCell().havingValue("Header");
        workbook.startTable();
        workbook.nextRow().nextCell().havingValue(1);
        assertThat(workbook.endTable(TABLE)).isSameAs(workbook.sheet("Two").cell("A2"));

        assertThat(build(workbook).getSheet("Two").getTables()).hasSize(1);
    }

    @Test
    void stayOnTheirOwnSheet() {
        SheetGenerator one = WorkbookGenerator.createSheet("One");
        RowGenerator row = one.nextRow();
        CellGenerator cell = row.nextCell();
        one.sheet("Two").nextCell().havingValue("two");

        row.nextRow().nextCell().havingValue("row");
        cell.row(4).nextCell().havingValue("cell");
        cell.nextCell().havingValue("beside");
        cell.cell("C8").havingValue("addressed");
        one.nextRow().nextCell().havingValue("sheet");

        XSSFSheet sheet = build(one.workbook()).getSheet("One");
        assertThat(convertToCell(sheet, "A2").getStringCellValue()).isEqualTo("row");
        assertThat(convertToCell(sheet, "A5").getStringCellValue()).isEqualTo("cell");
        assertThat(convertToCell(sheet, "B1").getStringCellValue()).isEqualTo("beside");
        assertThat(convertToCell(sheet, "C8").getStringCellValue()).isEqualTo("addressed");
        assertThat(convertToCell(sheet, "A9").getStringCellValue()).isEqualTo("sheet");
    }

    @Test
    void goOnBelowTheLastRowAndBesideTheRowsCurrentCell() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        RowGenerator first = sheet.nextRow();
        CellGenerator a = first.nextCell().havingValue("A1");
        first.nextCell().havingValue("B1");
        sheet.nextRow().nextCell().havingValue("A2");

        a.nextCell().havingValue("C1");
        sheet.row(0);
        sheet.nextRow().nextCell().havingValue("A3");
        first.nextRow().nextCell().havingValue("A4");

        XSSFSheet result = build(sheet.workbook()).getSheetAt(0);
        for (String cell : List.of("A1", "B1", "C1", "A2", "A3", "A4")) {
            assertThat(convertToCell(result, cell).getStringCellValue()).isEqualTo(cell);
        }
    }

    private static XSSFWorkbook build(WorkbookGenerator generator) {
        return (XSSFWorkbook) saveAndReopen(generator.createWorkbook());
    }
}
