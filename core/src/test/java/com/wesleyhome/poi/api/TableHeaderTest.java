package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.List;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

/** The headers of tables that are not made by a report. Excel was asked which ones it opens. */
class TableHeaderTest {

    private static final TableConfiguration BLUE =
        DefaultTableConfiguration.builder().tableStyle(TableStyle.TABLE_STYLE_MEDIUM_2).build();

    @Test
    void canHave255Characters() {
        assertThat(tableOf("x".repeat(255), "B").getTables()).hasSize(1);
    }

    @Test
    void cannotHaveMoreCharacters() {
        assertThatIllegalArgumentException().isThrownBy(() -> tableOf("A", "x".repeat(256)))
            .withMessageContaining("Report").withMessageContaining("A1:B2")
            .withMessageContaining("B1").withMessageContaining("255");
    }

    @ParameterizedTest
    @ValueSource(strings = {"A\u0001B", "\u0000", "\u001F"})
    void cannotHaveControlCharacters(String header) {
        assertThatIllegalArgumentException().isThrownBy(() -> tableOf(header, "B")).withMessageContaining("A1");
    }

    @ParameterizedTest
    @ValueSource(strings = {"a\tb", "a\nb", " ", "[#All]", "\uD83D\uDE00"})
    void canHaveOtherSpecialCharacters(String header) {
        assertThat(tableOf(header, "B").getTables()).hasSize(1);
    }

    @ParameterizedTest
    @CsvSource({"Name, NAME", "stra\u00DFe, STRASSE", "\uFB01, fi", "\u00E9, e\u0301", "A\u00ADB, AB", "\u03C3, \u03C2"})
    void cannotBeTheSameToExcel(String first, String second) {
        assertThatIllegalArgumentException().isThrownBy(() -> tableOf(first, second))
            .withMessageContaining("same header").withMessageContaining("B1");
    }

    @Test
    void canDifferInTheDotOfATurkishI() {
        assertThat(tableOf("\u0130", "i").getTables()).hasSize(1);
    }

    @Test
    void keepsAllColumnsWithoutAnyRows() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.startTable().generateCells(List.of("Name", "Score", "Rank"), CellGenerator::havingValue)
            .nextRow().generateRows(List.<List<String>>of(), (row, values) -> row.generateCells(values, CellGenerator::havingValue))
            .endTable(BLUE);

        XSSFSheet sheet = ((XSSFWorkbook) saveAndReopen(generator.createWorkbook())).getSheetAt(0);

        assertThat(sheet.getTables()).singleElement()
            .satisfies(table -> assertThat(table.getArea().formatAsString()).isEqualTo("A1:C2"));
    }

    @ParameterizedTest
    @ValueSource(strings = {"row", "sheet", "workbook"})
    void keepsAllColumnsWithoutAnyRowsWhereverItIsEnded(String where) {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cell("D1").startTable();
        generator.row().generateCells(List.of("Name", "Score", "Rank"), CellGenerator::havingValue);
        RowGenerator empty = generator.nextRow();
        switch (where) {
            case "row" -> empty.endTable(BLUE);
            case "sheet" -> generator.endTable(BLUE);
            default -> generator.workbook().endTable(BLUE);
        }

        assertThat(areaOfTheTable(generator)).isEqualTo("D1:F2");
    }

    @Test
    void endsWithoutRowsBeforeAGapInTheHeaderRow() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cell("F1").havingValue("A note");
        generator.cell("A1").havingValue("Name").startTable();
        generator.cell("B1").havingValue("Score");
        generator.nextRow().endTable(BLUE);

        assertThat(areaOfTheTable(generator)).isEqualTo("A1:B2");
    }

    @ParameterizedTest
    @ValueSource(strings = {"\u200C", "\u200D", "\u2060", "\uFEFF", "\u034F", "\u061C", "\u202E"})
    void cannotDifferOnlyInAnInvisibleCharacter(String invisible) {
        assertThatIllegalArgumentException().isThrownBy(() -> tableOf("AB", "A" + invisible + "B"))
            .withMessageContaining("same header");
    }

    private static String areaOfTheTable(SheetGenerator generator) {
        XSSFSheet sheet = ((XSSFWorkbook) saveAndReopen(generator.createWorkbook())).getSheetAt(0);
        assertThat(sheet.getTables()).hasSize(1);
        return sheet.getTables().get(0).getArea().formatAsString();
    }

    /** The file format reads _x0041_ as the letter A, once. */
    @ParameterizedTest
    @ValueSource(strings = {"_x0001_", "_xD83D_", "a_xDE00_", "\uD83D_xDE00_", "_xFFFF_", "_x005F_x0041_", "_x005f_x005F_", "a\uD83Db", "a\uDE00b"})
    void cannotHaveEscapesOrSurrogatesThatExcelRefuses(String header) {
        assertThatIllegalArgumentException().isThrownBy(() -> tableOf("A", header)).withMessageContaining("B1");
    }

    @ParameterizedTest
    @ValueSource(strings = {"_x0041_", "_x000A_", "_xD83D__xDE00_", "_x005F_", "_x005F_abc", "_x0041_x0042_"})
    void canHaveOtherEscapes(String header) {
        assertThat(tableOf(header, "B").getTables()).hasSize(1);
    }

    @Test
    void endsATableWithoutRowsInTheLastColumnOfItsHeader() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.nextRow().nextCell().havingValue("Only a title");
        generator.nextRow().startTable().havingValue("Name").nextCell().havingValue("Score");

        CellGenerator last = generator.nextRow().endTable(BLUE);

        assertThat(last.cellAddress()).hasToString("B3");
        XSSFSheet sheet = ((XSSFWorkbook) saveAndReopen(generator.createWorkbook())).getSheetAt(0);
        assertThat(sheet.getTables()).singleElement()
            .satisfies(table -> assertThat(table.getArea().formatAsString()).isEqualTo("A2:B3"));
    }

    private static XSSFSheet tableOf(String first, String second) {
        SheetGenerator generator = WorkbookGenerator.createSheet("Report");
        generator.nextCell().havingValue(first).startTable().nextCell().havingValue(second);
        generator.nextRow().nextCell().havingValue(1).nextCell().havingValue(2).endTable(BLUE);
        return ((XSSFWorkbook) saveAndReopen(generator.createWorkbook())).getSheetAt(0);
    }
}
