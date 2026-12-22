package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;

import java.io.ByteArrayOutputStream;
import java.io.PrintStream;
import java.util.ArrayList;
import java.util.List;
import java.util.TreeMap;
import java.util.Map;
import java.util.stream.IntStream;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;

class TableTest {

    private static final TableConfiguration BLUE =
        new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2);

    @Test
    void coversTheCellsBetweenItsStartAndItsEnd() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cell("B2").startTable();
        generator.row().generateCells(List.of("Name", "Score"), CellGenerator::havingValue)
            .nextRow().withStartColumn("B").generateCells(List.<Object>of("Ada", 99), CellGenerator::havingValue)
            .endTable(BLUE);

        XSSFSheet sheet = build(generator).getSheetAt(0);

        assertThat(sheet.getTables()).singleElement().satisfies(table -> {
            assertThat(table.getArea().formatAsString()).isEqualTo("B2:C3");
            assertThat(table.getName()).isEqualTo("Table1");
            assertThat(table.getDisplayName()).isEqualTo("Table1");
            assertThat(table.getStyle().getName()).isEqualTo("TableStyleMedium2");
            assertThat(table.getStyle().isShowRowStripes()).isTrue();
            assertThat(table.getStyle().isShowColumnStripes()).isFalse();
            assertThat(table.getStyle().isShowFirstColumn()).isFalse();
            assertThat(table.getStyle().isShowLastColumn()).isFalse();
            assertThat(table.getCTTable().isSetAutoFilter()).isTrue();
            assertThat(table.getColumns()).extracting(column -> column.getName()).containsExactly("Name", "Score");
        });
    }

    @ParameterizedTest
    @CsvSource({"B4, A2", "B2, A4", "A4, B2"})
    void canBeMarkedInAnyDirection(String start, String end) {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.cell("A2").havingValue("Name");
        generator.cell("B2").havingValue("Score");
        generator.cell("B4").havingValue(1);
        generator.cell(start).startTable();
        generator.cell(end).endTable(BLUE);

        assertThat(build(generator).getSheetAt(0).getTables()).singleElement().satisfies(table -> {
            assertThat(table.getArea().formatAsString()).isEqualTo("A2:B4");
            assertThat(table.getColumns()).extracting(column -> column.getName()).containsExactly("Name", "Score");
        });
    }

    @Test
    void endsAtACellThatSumsTheRowsAbove() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.nextCell().havingValue("Score").startTable()
            .nextRow().nextCell().havingValue(1)
            .nextRow().nextCell().havingValue(2)
            .nextRow().nextCell().sumOfPreviousXRows(2)
            .endTable(BLUE);

        assertThat(build(generator).getSheetAt(0).getTables().get(0).getArea().formatAsString()).isEqualTo("A1:A4");
    }

    @Test
    void isNumberedInTheOrderItWasAdded() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        Map<Integer, String> expected = new TreeMap<>();
        for (int i = 0; i < 12; i++) {
            // Not from top to bottom, so that this is about the order and not about the position.
            int row = (i * 5 % 12) * 3;
            generator.cell(row, 0).havingValue("Header").startTable();
            generator.cell(row + 1, 0).havingValue(i).endTable(BLUE);
            expected.put(row, "Table" + (i + 1));
        }
        addTable(generator.sheet("Other"), "Header");

        XSSFWorkbook workbook = build(generator);

        Map<Integer, String> names = new TreeMap<>();
        workbook.getSheetAt(0).getTables().forEach(table -> names.put(table.getStartRowIndex(), table.getName()));
        assertThat(names).isEqualTo(expected);
        assertThat(workbook.getSheet("Other").getTables()).extracting(XSSFTable::getName).containsExactly("Table13");
    }

    @Test
    void usesTheNamesThatExcelGivesTheStyles() {
        List<String> names = new ArrayList<>(List.of("None"));
        IntStream.rangeClosed(1, 21).forEach(i -> names.add("TableStyleLight" + i));
        IntStream.rangeClosed(1, 28).forEach(i -> names.add("TableStyleMedium" + i));
        IntStream.rangeClosed(1, 11).forEach(i -> names.add("TableStyleDark" + i));

        assertThat(TableStyle.values()).extracting(TableStyle::toString).containsExactlyElementsOf(names);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void cannotEndBeforeItStarts(WorkbookType type) {
        CellGenerator cell = WorkbookGenerator.createSheet(type).nextCell();

        assertThatIllegalStateException().isThrownBy(() -> cell.endTable(BLUE)).withMessageContaining("startTable");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void cannotStartInsideAnotherTable(WorkbookType type) {
        CellGenerator cell = WorkbookGenerator.createSheet(type).nextCell().startTable();

        assertThatIllegalStateException().isThrownBy(cell::startTable).withMessageContaining("endTable");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void mustEndBeforeTheWorkbookIsCreated(WorkbookType type) {
        CellGenerator cell = WorkbookGenerator.createSheet(type, "Data").cell("B2").startTable();

        assertThatIllegalStateException().isThrownBy(cell::createWorkbook)
            .withMessageContaining("Data").withMessageContaining("endTable");
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void mustEndOnTheSheetItStartedOn(WorkbookType type) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        workbook.sheet("One").nextCell().havingValue("Header").startTable();
        SheetGenerator other = workbook.sheet("Two");

        assertThatIllegalStateException().isThrownBy(() -> other.endTable(BLUE))
            .withMessageContaining("One").withMessageContaining("Two");

        // It can still be ended where it belongs.
        workbook.sheet("One").nextRow().nextCell().havingValue(1).endTable(BLUE);
        Workbook result = saveAndReopen(workbook.createWorkbook());
        assertThat(result.getSheet("Two").getPhysicalNumberOfRows()).isZero();
    }

    @Test
    void canBeOpenWhileItsSheetIsRenamed() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Before");
        sheet.nextCell().startTable().havingValue("Header");
        sheet.withSheetName("After");

        assertThatIllegalStateException().isThrownBy(sheet::createWorkbook).withMessageContaining("'After'");
        assertThatIllegalStateException().isThrownBy(() -> sheet.sheet("Before").endTable(BLUE))
            .withMessageContaining("started on sheet 'After'").withMessageContaining("end on sheet 'Before'");
        sheet.sheet("After").nextRow().nextCell().havingValue(1).endTable(BLUE);

        XSSFWorkbook workbook = build(sheet);
        assertThat(workbook.getSheet("After").getTables()).singleElement()
            .satisfies(table -> assertThat(table.getArea().formatAsString()).isEqualTo("A1:A2"));
        assertThat(workbook.getSheet("Before").getTables()).isEmpty();
    }

    @Test
    void needsARowBelowItsHeader() {
        CellGenerator table = WorkbookGenerator.createSheet("Report").nextCell().startTable().havingValue("Header").endTable(BLUE);

        assertThatIllegalArgumentException().isThrownBy(table::createWorkbook).withMessageContaining("Report");
    }

    @Test
    void isNumberedAcrossSheetsInTheOrderItWasAdded() {
        WorkbookGenerator generator = WorkbookGenerator.createNewWorkbook();
        generator.sheet("One");
        addTable(generator.sheet("Two"), "First");
        addTable(generator.sheet("One"), "Second");
        addTable(generator.sheet("Two").nextRow().sheet(), "Third");

        for (int i = 0; i < 2; i++) {
            XSSFWorkbook workbook = build(generator.sheet());
            assertThat(workbook.getTable("Table1").getDisplayName()).isEqualTo("Table1");
            assertThat(workbook.getTable("Table2").getDisplayName()).isEqualTo("Table2");
            assertThat(workbook.getTable("Table1").getColumns().get(0).getName()).isEqualTo("First");
            assertThat(workbook.getTable("Table2").getColumns().get(0).getName()).isEqualTo("Second");
            assertThat(workbook.getTable("Table3").getColumns().get(0).getName()).isEqualTo("Third");
        }
    }

    @Test
    void hasTheStyleOfReportTablesUnlessAnotherIsChosen() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.nextCell().havingValue("Header").startTable()
            .nextRow().nextCell().havingValue(1).endTable(new DefaultTableConfiguration(null));

        assertThat(build(generator).getSheetAt(0).getTables().get(0).getStyle().getName())
            .isEqualTo("TableStyleMedium6");
    }

    @Test
    void canBeEndedWithOnlyAStyle() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        CellGenerator last = generator.nextCell().havingValue("Header").startTable()
            .nextRow().nextCell().havingValue(1);

        assertThat(last.endTable(TableStyle.TABLE_STYLE_DARK_3)).isSameAs(last);

        assertThat(build(generator).getSheetAt(0).getTables()).extracting(XSSFTable::getStyleName).containsExactly("TableStyleDark3");
    }

    @Test
    void hasNoStyleNameWithoutAStyle() {
        SheetGenerator generator = WorkbookGenerator.createSheet();
        generator.nextCell().havingValue("Header").startTable()
            .nextRow().nextCell().havingValue(1)
            .endTable(new DefaultTableConfiguration(TableStyle.NONE));

        XSSFTable table = build(generator).getSheetAt(0).getTables().get(0);

        assertThat(table.getArea().formatAsString()).isEqualTo("A1:A2");
        assertThat(table.getCTTable().getTableStyleInfo().isSetName()).isFalse();
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, mode = EnumSource.Mode.EXCLUDE, names = "EXCEL_OPEN")
    void isLeftOutOfFormatsThatDoNotSupportTables(WorkbookType type) {
        PrintStream original = System.err;
        ByteArrayOutputStream printed = new ByteArrayOutputStream();
        System.setErr(new PrintStream(printed, true));
        Sheet sheet;
        try {
            SheetGenerator generator = WorkbookGenerator.createSheet(type);
            addTable(generator, "Header");
            sheet = saveAndReopen(generator.createWorkbook()).getSheetAt(0);
        } finally {
            System.setErr(original);
        }

        assertThat(convertToCell(sheet, "A1").getStringCellValue()).isEqualTo("Header");
        assertThat(convertToCell(sheet, "A2").getNumericCellValue()).isEqualTo(1);
        if (sheet instanceof XSSFSheet) {
            assertThat(((XSSFSheet) sheet).getTables()).isEmpty();
        }
        assertThat(printed.toString()).isEmpty();
    }

    private static void addTable(SheetGenerator generator, String header) {
        generator.nextRow().nextCell().havingValue(header).startTable()
            .nextRow().nextCell().havingValue(1).endTable(BLUE);
    }

    private static XSSFWorkbook build(SheetGenerator generator) {
        return (XSSFWorkbook) saveAndReopen(generator.createWorkbook());
    }

    @Test
    void sayWhichPartsOfTheirStyleTheyShow() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.startTable().havingValue("Amount").nextRow().nextCell().havingValue(1).endTable(TableStyle.TABLE_STYLE_MEDIUM_2);

        // Excel writes all of them as well, and does not leave out those that are false.
        assertThat(((XSSFSheet) saveAndReopen(sheet.createWorkbook()).getSheetAt(0)).getTables().get(0).getCTTable().getTableStyleInfo().xmlText())
            .contains("showFirstColumn=\"false\"", "showLastColumn=\"false\"", "showRowStripes=\"true\"", "showColumnStripes=\"false\"");
    }

    /** Neither has a text, so the first cell stays empty and only the address of the link is known. */
    private static List<Object> valuesWithoutText() {
        return List.of(new Link("https://example.com", null), new Object() {
            @Override
            public String toString() {
                return null;
            }
        });
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void canContainValuesWithoutText(WorkbookType type) {
        for (Object value : valuesWithoutText()) {
            SheetGenerator sheet = WorkbookGenerator.createSheet(type);
            sheet.startTable().havingValue("Page").nextRow().nextCell().havingValue(value).endTable(TableStyle.TABLE_STYLE_MEDIUM_2);

            assertThat(saveAndReopen(sheet.createWorkbook()).getSheetAt(0).getRow(1).getCell(0).getStringCellValue()).isEmpty();
        }
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void needsHeadersWithATextOnlyWhereItIsWritten(WorkbookType type) {
        for (Object value : valuesWithoutText()) {
            SheetGenerator sheet = WorkbookGenerator.createSheet(type);
            sheet.startTable().havingValue(value).nextRow().nextCell().havingValue(1).endTable(TableStyle.TABLE_STYLE_MEDIUM_2);

            if (type == WorkbookType.EXCEL_OPEN) {
                assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("needs a text as the header in A1");
            } else {
                assertThat(sheet.createWorkbook()).isNotNull();
            }
        }
    }
}
