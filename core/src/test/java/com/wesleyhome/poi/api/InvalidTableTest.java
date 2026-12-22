package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.DefaultTableConfiguration;
import com.wesleyhome.poi.api.internal.TableConfiguration;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.IOException;
import java.time.LocalDate;
import java.util.stream.Stream;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.junit.jupiter.params.provider.Arguments.arguments;

/** Tables that Excel would refuse to open. */
class InvalidTableTest {

    private static final TableConfiguration TABLE = DefaultTableConfiguration.builder().build();

    private final SheetGenerator sheet = WorkbookGenerator.createSheet("Data");

    static Stream<Arguments> headers() {
        return Stream.of(
            arguments("Name", 2026, "B1"),
            arguments("Name", LocalDate.of(2026, 1, 15), "B1"),
            arguments(true, "Name", "A1"),
            arguments("Name", null, "B1"),
            arguments("", "Name", "A1"),
            arguments("Name", "Name", "B1 is 'Name'"),
            arguments("Name", "NAME", "B1 is 'NAME'"));
    }

    @ParameterizedTest
    @MethodSource("headers")
    void hasHeadersThatAreNotDifferentTexts(Object first, Object second, String problem) {
        sheet.cell("A1").havingValue(first).startTable();
        sheet.cell("B1").havingValue(second);
        sheet.cell("B2").havingValue(1).endTable(TABLE);

        assertRefused(problem);
    }

    @Test
    void hasAFormulaAsAHeader() {
        sheet.cell("A1").withFormula("\"Na\"&\"me\"").startTable();
        sheet.cell("A2").havingValue(1).endTable(TABLE);

        assertRefused("A1");
    }

    @Test
    void hasAHeaderThatWasNeverFilledIn() {
        sheet.cell("A1").havingValue("Name").startTable();
        sheet.cell("C2").havingValue(1).endTable(TABLE);

        assertRefused("B1");
    }

    @ParameterizedTest
    @ValueSource(strings = {"A1", "A2", "B3"})
    void containsMergedCells(String merged) {
        sheet.cell("A1").havingValue("Name").startTable();
        sheet.cell("B1").havingValue("Score");
        sheet.cell("B3").havingValue(1).endTable(TABLE);
        sheet.cell(merged).mergeWithNextXCells(1);

        assertRefused("merged");
    }

    @ParameterizedTest
    @ValueSource(strings = {"A1", "B3"})
    void overlapsAnotherTable(String start) {
        addTable("A1", "Name", "B3");
        addTable(start, "Other", "C5");

        assertRefused("overlap");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void endsAboveOrLeftOfItsStart(WorkbookType type) {
        SheetGenerator generator = WorkbookGenerator.createSheet(type, "Data");
        generator.cell("B2").startTable();

        for (String end : new String[]{"B1", "A2", "A3", "C1"}) {
            assertThatIllegalArgumentException().isThrownBy(() -> generator.cell(end).endTable(TABLE))
                .withMessageContaining("'Data'").withMessageContaining("B2").withMessageContaining(end);
        }
    }

    @Test
    void isNotATableBesideMergedCellsOrAnotherTable() throws IOException {
        sheet.cell("A1").havingValue("Title").mergeWithNextXCells(1);
        addTable("A2", "Left", "A4");
        addTable("B2", "Right", "B4");
        addTable("A5", "Below", "B6");
        sheet.cell("C3").mergeWithNextXCells(1);

        try (Workbook workbook = sheet.createWorkbook()) {
            assertThat(workbook.getSheet("Data").getMergedRegions()).hasSize(2);
        }
    }

    /** Adds a table whose headers are the given text and the column number. */
    private void addTable(String start, String header, String end) {
        CellGenerator first = sheet.cell(start);
        CellGenerator last = sheet.cell(end);
        for (int column = first.columnNum(); column <= last.columnNum(); column++) {
            sheet.cell(first.rowNum(), column).havingValue(header + column);
        }
        first.startTable();
        last.endTable(TABLE);
    }

    private void assertRefused(String problem) {
        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
            .withMessageContaining("'Data'").withMessageContaining(problem);
    }
}
