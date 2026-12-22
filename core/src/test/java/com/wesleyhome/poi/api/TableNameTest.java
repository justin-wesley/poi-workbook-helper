package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.util.ArrayList;
import java.util.List;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class TableNameTest {

    private static final DefaultTableConfiguration PLAIN = new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2);

    /** Adds a table for each name, where null leaves the choice to the library. */
    private static WorkbookGenerator tables(String... names) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        for (int i = 0; i < names.length; i++) {
            addTable(workbook, i, names[i]);
        }
        return workbook;
    }

    private static void addTable(WorkbookGenerator workbook, int number, String name) {
        SheetGenerator sheet = workbook.sheet("Sheet " + number);
        sheet.startTable().havingValue("Amount").nextRow().nextCell().havingValue(number)
            .endTable(name == null ? PLAIN : PLAIN.withName(name));
    }

    private static List<String> namesOf(Workbook workbook) {
        List<String> names = new ArrayList<>();
        workbook.forEach(sheet -> {
            for (XSSFTable table : ((XSSFSheet) sheet).getTables()) {
                assertThat(table.getDisplayName()).isEqualTo(table.getName());
                names.add(table.getName());
            }
        });
        return names;
    }

    @ParameterizedTest
    @ValueSource(strings = {"Sales", "_sales", "\\sales", "Sales.2026", "Sales09", "Cafe\u0301", "\u092C\u093F\u0915\u094D\u0930\u0940", "\u0E22\u0E2D\u0E14\u0E02\u0E32\u0E22\u0E17\u0E35\u0E48", "Umsätze", "売上", "A", "RCost", "Report2026", "XFE1", "A1048577", "Q1_2026", "R0", "SUM"})
    void isTheOneThatWasChosen(String name) {
        assertThat(namesOf(saveAndReopen(tables(name).createWorkbook()))).containsExactly(name);
    }

    @ParameterizedTest
    @ValueSource(strings = {"", " Sales", "My Sales", "Sales-2026", "2026", ".Sales", "Sales!", "Sales[", "Sales?", "\u0301Sales", "Sales\u0661", "Sales\u00A0", "\uD83D\uDE00"})
    void containsOnlyCharactersOfNames(String name) {
        assertThatIllegalArgumentException().isThrownBy(() -> tables(name))
            .withMessage("A table cannot have the name '%s', which must start with a letter, an underscore or a backslash, "
                + "and can only contain these, digits and periods", name);
    }

    @ParameterizedTest
    @ValueSource(strings = {"A1", "q1", "FY26", "Tax2026", "A01", "XFD1048576", "R", "c", "RC", "R1C1", "r5", "C16385", "RC5", "R1Cost", "C5x"})
    void doesNotLookLikeACell(String name) {
        assertThatIllegalArgumentException().isThrownBy(() -> tables(name))
            .withMessage("A table cannot have the name '%s', which looks like the name of a cell, a row or a column to Excel", name);
    }

    @ParameterizedTest
    @ValueSource(strings = {"TRUE", "False", "_xlnm.Sales"})
    void hasNoOtherMeaning(String name) {
        assertThatIllegalArgumentException().isThrownBy(() -> tables(name))
            .withMessage("A table cannot have the name '%s', which has a meaning of its own in Excel", name);
    }

    @Test
    void hasAtMost255Characters() {
        String longest = "x".repeat(255);

        assertThat(namesOf(tables(longest).createWorkbook())).containsExactly(longest);
        assertThatIllegalArgumentException().isThrownBy(() -> tables(longest + "x"))
            .withMessageContaining("has more than 255 characters");
    }

    @ParameterizedTest
    @ValueSource(strings = {"Straße", "STRASSE", "strasse"})
    void isUniqueIgnoringCase(String name) {
        assertThatIllegalArgumentException().isThrownBy(() -> tables("Strasse", null, name))
            .withMessage("The workbook already has a table '%s', and Excel ignores case", name);
    }

    @ParameterizedTest
    @ValueSource(ints = {0, 1, 2, 3})
    void doesNotClashWithTheNamesOfOtherTables(int position) {
        List<String> names = new ArrayList<>();
        names.add(null);
        names.add(null);
        names.add(null);
        names.add(position, "TABLE2");
        List<String> expected = new ArrayList<>(List.of("Table1", "Table3", "Table4"));
        expected.add(position, "TABLE2");

        assertThat(namesOf(tables(names.toArray(new String[0])).createWorkbook())).isEqualTo(expected);
    }

    @Test
    void ofTablesWithoutOneFollowTheOrderInWhichTheyWereMade() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        workbook.sheet("Sheet 1");
        addTable(workbook, 0, null);
        addTable(workbook, 1, null);

        assertThat(namesOf(workbook.createWorkbook())).containsExactly("Table2", "Table1");
    }

    @Test
    void canBeUsedAfterTheTableWasRefused() {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook();
        CellGenerator header = workbook.sheet("Sales").startTable().havingValue("Amount");
        DefaultTableConfiguration sales = PLAIN.withName("Sales");
        assertThatIllegalArgumentException().isThrownBy(() -> header.endTable(sales.withTotals(TableTotals.labeled("Total"))));

        header.nextRow().nextCell().havingValue(1).endTable(sales);

        assertThat(namesOf(workbook.createWorkbook())).containsExactly("Sales");
    }

    @Test
    void goesWithEverythingElseOfTheConfiguration() {
        TableTotals totals = TableTotals.labeled("Total");

        assertThat(PLAIN.withName("Sales").withTotals(totals)).isEqualTo(PLAIN.withTotals(totals).withName("Sales"))
            .isEqualTo(new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2, totals, "Sales"));
        assertThat(PLAIN.getTableName()).isNull();
    }
}
