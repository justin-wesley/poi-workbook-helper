package com.wesleyhome.poi.api;

import com.wesleyhome.poi.api.internal.Hyperlink;
import com.wesleyhome.test.jupiter.annotations.GeneratedParametersTest;
import com.wesleyhome.test.jupiter.annotations.GenerationStrategy;
import com.wesleyhome.test.jupiter.annotations.ValuesFrom;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.EnumSource;

import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;
import java.util.TimeZone;
import java.util.function.Function;
import java.util.function.UnaryOperator;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;

class CellValueTest {

    /** Something to put into a cell, and what a reader of the saved file then finds there. */
    record Content(String name, UnaryOperator<CellGenerator> writer, CellType type, Function<Cell, Object> reader,
                   Object expected) {
        @Override
        public String toString() {
            return name;
        }
    }

    static List<Content> contents() {
        return List.of(
            value("text", CellType.STRING, Cell::getStringCellValue, "text"),
            value(42, CellType.NUMERIC, Cell::getNumericCellValue, 42.0),
            value(12.5, CellType.NUMERIC, Cell::getNumericCellValue, 12.5),
            value(true, CellType.BOOLEAN, Cell::getBooleanCellValue, true),
            value(LocalDate.of(2026, 1, 15), CellType.NUMERIC, Cell::getLocalDateTimeCellValue,
                LocalDateTime.of(2026, 1, 15, 0, 0)),
            value(LocalDateTime.of(2026, 1, 15, 13, 45), CellType.NUMERIC, Cell::getLocalDateTimeCellValue,
                LocalDateTime.of(2026, 1, 15, 13, 45)),
            value(new Hyperlink("https://example.com/a b", "a link"), CellType.STRING,
                cell -> cell.getStringCellValue() + " to " + cell.getHyperlink().getAddress(),
                "a link to https://example.com/a+b"),
            new Content("formula", cell -> cell.withFormula("Z9*%d", 2), CellType.FORMULA, Cell::getCellFormula, "Z9*2"),
            new Content("nothing", cell -> cell.havingValue(null), CellType.BLANK, Cell::getStringCellValue, ""));
    }

    private static Content value(Object value, CellType type, Function<Cell, Object> reader, Object expected) {
        return new Content(value.getClass().getSimpleName(), cell -> cell.havingValue(value), type, reader, expected);
    }

    @GeneratedParametersTest
    void writesEachKindOfContentInEveryFormat(WorkbookType type, @ValuesFrom("contents") Content content) {
        assertContains(content, type, content.writer());
    }

    @GeneratedParametersTest(strategy = GenerationStrategy.PAIRWISE)
    void replacesTheEarlierContentWhateverItsKind(WorkbookType type, @ValuesFrom("contents") Content earlier,
                                                  @ValuesFrom("contents") Content later) {
        assertContains(later, type, cell -> later.writer().apply(earlier.writer().apply(cell)));
    }

    private static void assertContains(Content content, WorkbookType type, UnaryOperator<CellGenerator> writer) {
        CellGenerator generator = writer.apply(WorkbookGenerator.createSheet(type).nextCell());
        Cell cell = convertToCell(saveAndReopen(generator.createWorkbook()).getSheetAt(0), "A1");

        assertThat(cell.getCellType()).isEqualTo(content.type());
        assertThat(content.reader().apply(cell)).isEqualTo(content.expected());
        assertThat(cell.getHyperlink() != null).isEqualTo(content.name().equals("Hyperlink"));
    }
    @Test
    void sumsTheRowsAbove() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(1)
            .nextRow().nextCell().havingValue(2)
            .nextRow().nextCell().havingValue(3)
            .nextRow().nextCell().sumOfPreviousXRows(3)
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "A4").getCellFormula()).isEqualTo("SUM(A1:A3)");
    }

    @Test
    void takesAFormulaWithoutArgumentsAsItIs() {
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(200)
            .nextCell().withFormula("A1*10%")
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "B1").getCellFormula()).isEqualTo("A1*10%");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void keepsALocalTimeThatTheDefaultTimeZoneSkips(WorkbookType type) {
        TimeZone original = TimeZone.getDefault();
        TimeZone.setDefault(TimeZone.getTimeZone("America/New_York"));
        try {
            LocalDateTime skipped = LocalDateTime.of(2026, 3, 8, 2, 30);
            Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet(type)
                .nextCell().havingValue(skipped)
                .nextCell().havingValue(skipped.toLocalDate())
                .createWorkbook()).getSheetAt(0);

            assertThat(convertToCell(sheet, "A1").getLocalDateTimeCellValue()).isEqualTo(skipped);
            assertThat(convertToCell(sheet, "B1").getLocalDateTimeCellValue())
                .isEqualTo(skipped.toLocalDate().atStartOfDay());
        } finally {
            TimeZone.setDefault(original);
        }
    }

    @Test
    void writesOldStyleDates() {
        LocalDateTime dateTime = LocalDateTime.of(2026, 1, 15, 13, 45);
        Timestamp timestamp = Timestamp.valueOf(dateTime);
        Sheet sheet = saveAndReopen(WorkbookGenerator.createSheet()
            .nextCell().havingValue(java.sql.Date.valueOf(dateTime.toLocalDate()))
            .nextCell().havingValue(timestamp)
            .nextCell().havingValue(new java.util.Date(timestamp.getTime()))
            .createWorkbook()).getSheetAt(0);

        assertThat(convertToCell(sheet, "A1").getLocalDateTimeCellValue())
            .isEqualTo(dateTime.toLocalDate().atStartOfDay());
        assertThat(convertToCell(sheet, "B1").getLocalDateTimeCellValue()).isEqualTo(dateTime);
        assertThat(convertToCell(sheet, "C1").getLocalDateTimeCellValue()).isEqualTo(dateTime);
    }
}
