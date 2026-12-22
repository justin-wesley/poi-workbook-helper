package com.wesleyhome.poi.api;

import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn;

import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;
import java.util.Map;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.TableStyle.TABLE_STYLE_MEDIUM_2;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static com.wesleyhome.poi.api.TotalsRowFunction.AVERAGE;
import static com.wesleyhome.poi.api.TotalsRowFunction.COUNT;
import static com.wesleyhome.poi.api.TotalsRowFunction.MAX;
import static com.wesleyhome.poi.api.TotalsRowFunction.NONE;
import static com.wesleyhome.poi.api.TotalsRowFunction.SUM;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatIllegalStateException;
import static org.assertj.core.data.Offset.offset;

class TableTotalsTest {

    private static final TableTotals AMOUNTS = TableTotals.labeled("Total").with("Amount", SUM);

    /** A table in A1:C4 without its end. */
    private static SheetGenerator sales(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Sales");
        sheet.startTable().generateCells(List.of("Region", "Date", "Amount"), CellGenerator::havingValue);
        sale(sheet, "North", 1, 1200);
        sale(sheet, "South", 2, 950);
        sale(sheet, "West", 6, 1475);
        return sheet;
    }

    private static void sale(SheetGenerator sheet, String region, int day, double amount) {
        sheet.nextRow().nextCell().havingValue(region)
            .nextCell().havingValue(LocalDate.of(2026, 1, day)).withDateFormat()
            .nextCell().havingValue(amount).withCurrencyFormat();
    }

    private static Sheet reopened(SheetGenerator sheet) {
        return saveAndReopen(sheet.createWorkbook()).getSheetAt(0);
    }

    @Test
    void areARowBelowTheData() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);

        XSSFTable table = ((XSSFSheet) reopened(sheet)).getTables().get(0);

        CTTable written = table.getCTTable();
        assertThat(written.getRef()).isEqualTo("A1:C5");
        assertThat(written.getAutoFilter().getRef()).isEqualTo("A1:C4");
        assertThat(written.getTotalsRowCount()).isEqualTo(1);
        CTTableColumn[] columns = written.getTableColumns().getTableColumnArray();
        assertThat(columns[0].getTotalsRowLabel()).isEqualTo("Total");
        assertThat(columns[0].isSetTotalsRowFunction()).isFalse();
        assertThat(columns[1].isSetTotalsRowLabel() || columns[1].isSetTotalsRowFunction()).isFalse();
        assertThat(columns[2].getTotalsRowFunction()).hasToString("sum");
        assertThat(convertToCell(table.getXSSFSheet(), "A5").getStringCellValue()).isEqualTo("Total");
        assertThat(convertToCell(table.getXSSFSheet(), "C5").getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[Amount])");
    }

    /** These have no tables, but the row is as useful there. */
    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_OPEN", mode = EnumSource.Mode.EXCLUDE)
    void areWrittenInFormatsWithoutTables(WorkbookType type) {
        SheetGenerator sheet = sales(type);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);

        Sheet written = reopened(sheet);

        assertThat(convertToCell(written, "A5").getStringCellValue()).isEqualTo("Total");
        assertThat(convertToCell(written, "C5").getCellFormula()).isEqualTo("SUBTOTAL(109,C2:C4)");
    }

    /** Programs that do not calculate, such as the protected view of Excel, show the value in the file. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void haveTheirValuesInTheFile(WorkbookType type) {
        Map<TotalsRowFunction, Double> expected = Map.of(SUM, 3625.0, TotalsRowFunction.MIN, 950.0, MAX, 1475.0,
            AVERAGE, 3625 / 3.0, COUNT, 3.0, TotalsRowFunction.STD_DEV, 262.5991);
        expected.forEach((function, value) -> {
            SheetGenerator sheet = sales(type);
            sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amount", function));

            Cell cell = convertToCell(reopened(sheet), "C5");

            assertThat(cell.getCellType()).isEqualTo(CellType.FORMULA);
            assertThat(cell.getNumericCellValue()).as(function.name()).isCloseTo(value, offset(0.0001));
        });
    }

    @Test
    void leaveValuesToExcelThatDependOnFormulas() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.startTable().havingValue("Twice").nextRow().nextCell().withFormula("2*21")
            .nextRow().nextCell().havingValue(7).endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(0, SUM));

        XSSFSheet written = (XSSFSheet) reopened(sheet);

        assertThat(written.getRow(3).getCell(0).getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[Twice])");
        assertThat(written.getRow(3).getCell(0).getCTCell().isSetV()).isFalse();
    }

    /** Excel shows the total of an error as that error. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leaveValuesToExcelThatDependOnErrors(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type).autosize(0, 1);
        sheet.startTable().generateCells(List.of("Ratio", "Count"), CellGenerator::havingValue)
            .nextRow().generateCells(List.of(Double.NaN, Double.POSITIVE_INFINITY), CellGenerator::havingValue)
            .nextRow().generateCells(List.of(7, 7), CellGenerator::havingValue)
            .endTable(TABLE_STYLE_MEDIUM_2, TableTotals.of(List.of(SUM, COUNT)));

        Sheet written = reopened(sheet);

        assertThat(convertToCell(written, "A4").getCellFormula()).startsWith("SUBTOTAL(109");
        assertThat(convertToCell(written, "A4").getNumericCellValue()).isZero();
        assertThat(convertToCell(written, "B4").getNumericCellValue()).isEqualTo(2);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leaveATotalToExcelThatIsTooLarge(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type).autosize(0);
        sheet.startTable().havingValue("Huge").nextRow().nextCell().havingValue(1.7e308).nextRow().nextCell().havingValue(1.7e308)
            .endTable(TABLE_STYLE_MEDIUM_2, TableTotals.of(List.of(SUM)));

        Cell total = convertToCell(reopened(sheet), "A4");

        assertThat(total.getCellFormula()).startsWith("SUBTOTAL(109");
        assertThat(total.getCachedFormulaResultType()).isEqualTo(CellType.NUMERIC);
    }

    /** The number becomes an error cell, and then all functions but the count show that error. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leaveValuesToExcelThatAreErrors(WorkbookType type) {
        for (TotalsRowFunction function : List.of(SUM, TotalsRowFunction.MIN, MAX, AVERAGE, COUNT, TotalsRowFunction.STD_DEV)) {
            for (double noNumber : new double[]{Double.NaN, Double.POSITIVE_INFINITY}) {
                SheetGenerator sheet = sales(type);
                sheet.cell("C3").havingValue(noNumber);
                sheet.cell("C4").endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amount", function));

                Cell cell = convertToCell(reopened(sheet), "C5");

                assertThat(cell.getNumericCellValue()).as("%s with %s", function, noNumber).isEqualTo(function == COUNT ? 3 : 0);
            }
        }
    }

    /** Excel does not count the cells that are themselves a SUBTOTAL. */
    @Test
    void leaveTheCountOfFormulasToExcel() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.cell("C3").withFormula("SUBTOTAL(9,C2)");
        sheet.cell("C4").endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amount", COUNT));

        assertThat(((XSSFCell) convertToCell(reopened(sheet), "C5")).getCTCell().isSetV()).isFalse();
    }

    @Test
    void ignoreTextsLikeExcel() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.startTable().havingValue("Mixed").nextRow().nextCell().havingValue("n/a").nextRow().nextCell().havingValue(7)
            .nextRow().nextCell().havingValue(true).nextRow().nextCell().nextRow().nextCell().havingValue(9)
            .endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(0, AVERAGE));

        assertThat(convertToCell(reopened(sheet), "A7").getNumericCellValue()).isEqualTo(8);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void haveTheNumberFormatOfTheirColumn(WorkbookType type) {
        SheetGenerator sheet = sales(type);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled("Latest").with("Date", MAX).with("Amount", SUM));
        SheetGenerator counted = sales(type);
        counted.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Date", TotalsRowFunction.STD_DEV).with("Amount", COUNT));

        Row totals = reopened(sheet).getRow(4);
        assertThat(totals.getCell(1).getCellStyle().getDataFormatString()).isEqualTo("m/d/yy");
        assertThat(totals.getCell(2).getCellStyle().getDataFormatString()).startsWith("\"$\"#,##0");
        Row counts = reopened(counted).getRow(4);
        assertThat(counts.getCell(1).getCellStyle().getDataFormatString()).as("days between dates").isEqualTo("General");
        assertThat(counts.getCell(2).getCellStyle().getDataFormatString()).as("a count of dollars").isEqualTo("General");
    }

    @Test
    void showADeviationOfAmountsAsAnAmount() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amount", TotalsRowFunction.STD_DEV));

        assertThat(convertToCell(reopened(sheet), "C5").getCellStyle().getDataFormatString()).startsWith("\"$\"#,##0");
    }

    @Test
    void doNotTakeTheNumberFormatOfTheHeader() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.startTable().havingValue("Amount").withNumericFormat().nextRow().nextCell().endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(0, SUM));

        assertThat(convertToCell(reopened(sheet), "A3").getCellStyle().getDataFormatString()).isEqualTo("General");
    }

    @Test
    void canHaveAStyleOfTheirOwn() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);
        sheet.cell("C5").withAccountingFormat().withItalicFont();

        Cell cell = convertToCell(reopened(sheet), "C5");

        assertThat(cell.getCellStyle().getDataFormatString()).contains("0.00");
        assertThat(cell.getSheet().getWorkbook().getFontAt(cell.getCellStyle().getFontIndex()).getItalic()).isTrue();
    }

    @Test
    void canHaveAFormulaOfTheirOwn() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.withFormula("Amount", "=SUM(C2:C4)*2"));

        XSSFSheet written = (XSSFSheet) reopened(sheet);

        assertThat(convertToCell(written, "C5").getCellFormula()).isEqualTo("SUM(C2:C4)*2");
        CTTableColumn column = written.getTables().get(0).getCTTable().getTableColumns().getTableColumnArray(2);
        assertThat(column.getTotalsRowFunction()).hasToString("custom");
        assertThat(column.getTotalsRowFormula().getStringValue()).isEqualTo("SUM(C2:C4)*2");
    }

    @Test
    void takeOneFunctionForEachColumnFromTheLeft() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(new DefaultTableConfiguration(TABLE_STYLE_MEDIUM_2, List.of(COUNT, NONE, SUM)));

        Row totals = reopened(sheet).getRow(4);

        assertThat(totals.getCell(0).getCellFormula()).isEqualTo("SUBTOTAL(103,Table1[Region])");
        assertThat(totals.getCell(1)).satisfiesAnyOf(cell -> assertThat(cell).isNull(),
            cell -> assertThat(cell.getCellType()).isEqualTo(CellType.BLANK));
        assertThat(totals.getCell(2).getCellFormula()).isEqualTo("SUBTOTAL(109,Table1[Amount])");
    }

    @Test
    void areFollowedByTheNextRowAndTheNextTable() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        CellGenerator end = sheet.cell("C4");
        assertThat(sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS)).isSameAs(end);
        assertThat(sheet.cell()).isSameAs(end);

        sheet.nextRow().startTable().havingValue("Next").nextRow().nextCell().havingValue(1)
            .endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Next", SUM));

        assertThat(((XSSFSheet) reopened(sheet)).getTables()).extracting(table -> table.getCTTable().getRef())
            .containsExactlyInAnyOrder("A1:C5", "A6:A8");
    }

    @Test
    void canBeCreatedAgainWithMoreData() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);
        sheet.createWorkbook();
        sheet.cell("C2").havingValue(0);

        assertThat(convertToCell(reopened(sheet), "C5").getNumericCellValue()).isEqualTo(2425);
    }

    @Test
    void doNotMakeARowIfThereIsNothingInIt() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(new DefaultTableConfiguration(TABLE_STYLE_MEDIUM_2, List.of(NONE, NONE, NONE)));

        CTTable table = ((XSSFSheet) reopened(sheet)).getTables().get(0).getCTTable();

        assertThat(table.getRef()).isEqualTo("A1:C4");
        assertThat(table.isSetTotalsRowCount()).isFalse();
    }

    /** Within a reference to a column, these need an apostrophe in front of them. */
    @ParameterizedTest
    @CsvSource(quoteCharacter = '|', value = {"Price [$], Price '[$']", "# of items, '# of items", "Year's, Year''s", "A b, A b",
        "#, '#", "#All, '#All", "@x, '@x", "a@b, a'@b", "', ''", "'', ''''", "[, '[", "], ']", "a'b[c]#d, a''b'[c']'#d", "| lead|, [ lead]", "|trail |, [trail ]",
        "|a,b|, |a,b|", "a:b, a:b", "{x}, {x}", "=x, =x", "A1, A1", "TRUE, TRUE", "\u65e5\u672c, \u65e5\u672c", "\u00a0nb, \u00a0nb", "|line\nbreak|, line_x000a_break",
        "_x0041_, _x005F_x0041_", "|&<>|, |&<>|", "|\"q\"|, |\"q\"|"})
    void referToColumnsWithSpecialCharacters(String header, String written) {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.startTable().havingValue(header).nextRow().nextCell().havingValue(1)
            .endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(header, SUM));

        assertThat(((XSSFSheet) sheet.createWorkbook().getSheetAt(0)).getRow(2).getCell(0).getCTCell().getF().getStringValue())
            .isEqualTo("SUBTOTAL(109,Table1[" + written + "])");
    }

    @ParameterizedTest
    @ValueSource(strings = {"a\u0001b", "\u000B", "\uFFFE", "\uD800"})
    void refuseLabelsThatExcelDoesNotOpen(String label) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled(label)))
            .withMessage("The table A1:C4 on sheet 'Sales' cannot have the label below 'Region', which has a character that Excel does not allow");
    }

    @Test
    void nameTheColumnOfARefusedLabelWhereverTheTableStarts() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.cell("C3").startTable().havingValue("a").nextCell().havingValue("b");
        sheet.cell("D4").havingValue(2);

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.withLabel("b", "\u0001")))
            .withMessageContaining("the label below 'b'");
    }

    @Test
    void refuseLabelsThatAreTooLongForExcel() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.withLabel(1, "x".repeat(16_382))))
            .withMessageContaining("'Date', which has more than 16381 characters");
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.withLabel(1, "\t\n&".repeat(5460) + "x"));
        assertThat(convertToCell(reopened(sheet), "B5").getStringCellValue()).hasSize(16_381);
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void needARowBelowTheTable(WorkbookType type) {
        int lastRow = type == WorkbookType.EXCEL_BIN ? 65_536 : 1_048_576;
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Sales");
        sheet.cell("A" + (lastRow - 1)).startTable().havingValue("Amount");
        sheet.nextRow().nextCell().havingValue(1);

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amount", SUM)))
            .withMessage("The table A%d:A%d on sheet 'Sales' needs a row below it for its totals, but row %d is the last one",
                lastRow - 1, lastRow, lastRow);
    }

    @Test
    void refuseALabelAndACalculationForTheSameColumn() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);

        for (TableTotals totals : List.of(TableTotals.labeled("Total").with("Region", COUNT), TableTotals.labeled("Total").withFormula(0, "1+1"),
            TableTotals.NONE.with("Region", COUNT).withLabel(0, "Total"))) {
            assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, totals))
                .withMessage("The totals row cannot show both the label 'Total' and a calculation below 'Region'. "
                    + "Use withLabel to put the label below another column");
        }
    }

    @Test
    void replaceAnEarlierEntryOfTheSameKind() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled("Total").withLabel("Region", "All").with("Amount", SUM).withFormula(2, "1+1")
            .with("Date", COUNT).with("Date", NONE));

        Row totals = reopened(sheet).getRow(4);

        assertThat(totals.getCell(0).getStringCellValue()).isEqualTo("All");
        assertThat(totals.getCell(1)).isNull();
        assertThat(totals.getCell(2).getCellFormula()).isEqualTo("1+1");
    }

    @Test
    void areEqualIfTheyShowTheSame() {
        assertThat(TableTotals.labeled("Total").with("Amount", SUM)).isEqualTo(AMOUNTS).hasSameHashCodeAs(AMOUNTS)
            .isNotEqualTo(TableTotals.labeled("Total"));
    }

    @Test
    void refuseAColumnThatIsNotThere() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amont", SUM)))
            .withMessageContaining("'Amont'").withMessageContaining("Region, Date, Amount");
        for (int position : new int[]{-1, 3}) {
            assertThatIllegalArgumentException()
                .isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(position, SUM)))
                .withMessageContaining(" " + position).withMessageContaining("3 columns");
        }
        // The table is still open.
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("amount", SUM));
        assertThat(reopened(sheet).getRow(4)).isNotNull();
    }

    @ParameterizedTest
    @ValueSource(strings = {"A5", "C5"})
    void refuseToReplaceWhatIsBelowTheTable(String cell) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.cell(cell).havingValue("already here");
        sheet.cell("C4");

        assertThatIllegalStateException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS))
            .withMessageContaining(cell).withMessageContaining("Sales");
    }

    @ParameterizedTest
    @ValueSource(strings = {"A5", "B5", "C5"})
    void cannotBeReplacedAfterwards(String cell) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);
        sheet.cell(cell).havingValue("something else");

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("A1:C5")
            .withMessageContaining(cell + " cannot");
    }

    @Test
    void belongToTheirColumnsWhereverTheTableStarts() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.cell("C3").startTable().havingValue("a").nextCell().havingValue("b").nextCell().havingValue("c");
        sheet.cell("C4").havingValue(1);
        sheet.cell("D4").havingValue(2);
        sheet.cell("E4").havingValue(3).withNumericFormat();
        // The last value decides about the format, and not the blank cell below it.
        sheet.cell("E5").endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled("All").withFormula(1, "D4*2").with("c", AVERAGE));

        XSSFSheet written = (XSSFSheet) reopened(sheet);

        CTTableColumn[] columns = written.getTables().get(0).getCTTable().getTableColumns().getTableColumnArray();
        assertThat(columns[0].getTotalsRowLabel()).isEqualTo("All");
        assertThat(columns[1].getTotalsRowFormula().getStringValue()).isEqualTo("D4*2");
        assertThat(columns[2].getTotalsRowFunction()).hasToString("average");
        assertThat(convertToCell(written, "E6").getCellFormula()).isEqualTo("SUBTOTAL(101,Table1[c])");
        assertThat(convertToCell(written, "E6").getCellStyle().getDataFormatString()).isEqualTo("#,##0.00");
    }

    @Test
    void doNotTurnOffTheCheckOfOtherFormulas() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);
        sheet.sheet("Later").nextCell().withFormula("SUM(");

        assertThatThrownBy(sheet::createWorkbook).hasMessageStartingWith("The formula 'SUM(' in cell A1 on sheet 'Later' cannot be read")
            .hasCauseInstanceOf(FormulaParseException.class);
    }

    /** The formula that a label looks like is not the label. */
    @Test
    void cannotBecomeAFormula() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.labeled("1+1"));
        sheet.cell("A5").withFormula("1+1");

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("A5 cannot");
    }

    @Test
    void goWhereCellsWereOnlyStyledBefore() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN);
        sheet.cell("B5").withItalicFont();
        sheet.cell("C5").withItalicFont();
        sheet.cell("C4").endTable(TABLE_STYLE_MEDIUM_2, AMOUNTS);

        Cell cell = convertToCell(reopened(sheet), "C5");

        assertThat(cell.getCellFormula()).startsWith("SUBTOTAL(109");
        assertThat(cell.getSheet().getWorkbook().getFontAt(cell.getCellStyle().getFontIndex()).getItalic()).isTrue();
    }

    @Test
    void showADeviationOfTimesInDays() {
        SheetGenerator sheet = WorkbookGenerator.createSheet();
        sheet.startTable().havingValue("Time");
        for (int hour : new int[]{0, 12}) {
            sheet.nextRow().nextCell().havingValue(LocalDateTime.of(2026, 1, 1, hour, 0)).withDateTimeFormat();
        }
        sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.of(List.of(TotalsRowFunction.STD_DEV)));

        Cell cell = convertToCell(reopened(sheet), "A4");

        assertThat(cell.getCellStyle().getDataFormatString()).isEqualTo("General");
        assertThat(cell.getNumericCellValue()).isCloseTo(Math.sqrt(0.125), offset(0.0001));
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void needDataToSumUp(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        sheet.startTable().havingValue("Amount");

        assertThatIllegalArgumentException().isThrownBy(() -> sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with("Amount", SUM)))
            .withMessageContaining("at least one row below its header");
    }

    /** Excel would show an error, or 0 for the least and the greatest value. The one row of an empty report is blank as well. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void areBlankIfThereIsNothingToCalculate(WorkbookType type) {
        for (Object value : new Object[]{null, "n/a", true}) {
            SheetGenerator sheet = WorkbookGenerator.createSheet(type);
            sheet.startTable().generateCells(List.of("a", "b", "c", "d", "e", "f"), CellGenerator::havingValue).nextRow();
            for (int column = 0; column < 6; column++) {
                sheet.cell(1, column).havingValue(value);
            }
            sheet.endTable(TABLE_STYLE_MEDIUM_2, TableTotals.of(List.of(TotalsRowFunction.MIN, MAX, AVERAGE, TotalsRowFunction.STD_DEV, SUM, COUNT)));

            Sheet written = reopened(sheet);

            assertThat(written.getRow(2)).extracting(Cell::getCellType)
                .containsExactly(CellType.BLANK, CellType.BLANK, CellType.BLANK, CellType.BLANK, CellType.FORMULA, CellType.FORMULA);
            assertThat(written.getRow(2).getCell(4).getNumericCellValue()).isZero();
            assertThat(written.getRow(2).getCell(5).getNumericCellValue()).isEqualTo(value == null ? 0 : 1);
            if (type == WorkbookType.EXCEL_OPEN) {
                CTTable table = ((XSSFSheet) written).getTables().get(0).getCTTable();
                assertThat(table.getTotalsRowCount()).isEqualTo(1);
                assertThat(table.getTableColumns().getTableColumnArray()).extracting(CTTableColumn::isSetTotalsRowFunction)
                    .containsExactly(false, false, false, false, true, true);
            }
        }
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void haveNoDeviationOfOneValue(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        sheet.startTable().generateCells(List.of("a", "b", "c", "d"), CellGenerator::havingValue).nextRow().generateCells(List.of(5, 5, 5, 5), CellGenerator::havingValue)
            .endTable(TABLE_STYLE_MEDIUM_2, TableTotals.of(List.of(TotalsRowFunction.STD_DEV, AVERAGE, TotalsRowFunction.MIN, MAX)));

        Row totals = reopened(sheet).getRow(2);

        assertThat(totals.getCell(0).getCellType()).isEqualTo(CellType.BLANK);
        for (int column = 1; column < 4; column++) {
            assertThat(totals.getCell(column).getNumericCellValue()).isEqualTo(5);
        }
    }

    /** Only Excel knows whether these are numbers. */
    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void areWrittenIfTheColumnHasFormulas(WorkbookType type) {
        for (TotalsRowFunction function : List.of(TotalsRowFunction.MIN, MAX, AVERAGE, TotalsRowFunction.STD_DEV)) {
            SheetGenerator sheet = WorkbookGenerator.createSheet(type);
            sheet.startTable().havingValue("a").nextRow().nextCell().withFormula("1+1").endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(0, function));

            assertThat(convertToCell(reopened(sheet), "A3").getCellType()).as(function.name()).isEqualTo(CellType.FORMULA);
        }
    }

    /** Formats without tables do not care about what is in this row. */
    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_OPEN", mode = EnumSource.Mode.EXCLUDE)
    void leaveAnotherFormulaInTheirPlaceAlone(WorkbookType type) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type);
        sheet.startTable().havingValue("a").nextRow().nextCell().endTable(TABLE_STYLE_MEDIUM_2, TableTotals.NONE.with(0, AVERAGE));
        sheet.cell("A3").withFormula("1+1");

        assertThat(convertToCell(reopened(sheet), "A3").getCellFormula()).isEqualTo("1+1");
    }

}
