package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import org.junit.jupiter.params.provider.ValueSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn;

import java.util.List;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

class TableFormulaTest {

    private static final DefaultTableConfiguration SALES = new DefaultTableConfiguration(TableStyle.TABLE_STYLE_MEDIUM_2).withName("Sales");
    private static final TableTotals TOTALS = TableTotals.labeled("Total").with("Quantity", TotalsRowFunction.SUM);

    /** The table Sales in B2:E4 of sheet Data, with a totals row, and a formula in its last column and in B2 of sheet Summary. */
    private static SheetGenerator sales(WorkbookType type, String inTable, String outside) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        // Before the table exists.
        CellGenerator summary = workbook.sheet("Summary").cell("B2");
        if (outside != null) {
            summary.withFormula(outside);
        }
        SheetGenerator sheet = workbook.sheet("Data");
        sheet.cell("B2").startTable();
        row(sheet, 1, "Product", "Quantity", "Unit price", "Amount [$]");
        row(sheet, 2, "Keyboard", 3, 80, null);
        row(sheet, 3, "Monitor", 2, 250, null);
        if (inTable != null) {
            sheet.cell("E3").withFormula(inTable);
            sheet.cell("E4").withFormula(inTable);
        }
        sheet.cell("E4").endTable(SALES.withTotals(TOTALS));
        return sheet;
    }

    private static void row(SheetGenerator sheet, int rowNum, Object... values) {
        for (int i = 0; i < values.length; i++) {
            sheet.cell(rowNum, i + 1).havingValue(values[i]);
        }
    }

    private static Workbook inTable(String formula) {
        return saveAndReopen(sales(WorkbookType.EXCEL_OPEN, formula, null).createWorkbook());
    }

    private static Workbook outside(String formula) {
        return saveAndReopen(sales(WorkbookType.EXCEL_OPEN, null, formula).createWorkbook());
    }

    private static Cell cell(Workbook workbook, String sheet, String name) {
        return convertToCell(workbook.getSheet(sheet), name);
    }

    private static double valueOf(Cell cell) {
        return cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator().evaluate(cell).getNumberValue();
    }

    @Test
    void referToATableThatIsAddedLater() {
        Workbook workbook = outside("SUM(Sales[Unit price])");

        assertThat(cell(workbook, "Summary", "B2").getCellFormula()).isEqualTo("SUM(Sales[Unit price])");
        assertThat(valueOf(cell(workbook, "Summary", "B2"))).isEqualTo(330);
    }

    @Test
    void referToTheirOwnRowOfTheTable() {
        Workbook workbook = inTable("=[@Quantity]*[@[Unit price]]");

        assertThat(cell(workbook, "Data", "E3").getCellFormula()).isEqualTo("Sales[[#This Row],[Quantity]]*Sales[[#This Row],[Unit price]]");
        assertThat(valueOf(cell(workbook, "Data", "E3"))).isEqualTo(240);
        assertThat(valueOf(cell(workbook, "Data", "E4"))).isEqualTo(500);
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "SUM([Quantity])                             | SUM(Sales[Quantity])",
        "sales[@quantity]                            | Sales[[#This Row],[Quantity]]",
        "[@ Unit price ]                             | Sales[[#This Row],[Unit price]]",
        "SUM([@[Quantity]:[Unit price]])             | SUM(Sales[[#This Row],[Quantity]:[Unit price]])",
        "SUM([[#This Row],[Quantity]])               | SUM(Sales[[#This Row],[Quantity]])",
        "COUNTA([@])                                 | COUNTA(Sales[#This Row])",
        "COUNTA([#This Row])                         | COUNTA(Sales[#This Row])",
        "[@Quantity]&\"[@Price] of Sales\"           | Sales[[#This Row],[Quantity]]&\"[@Price] of Sales\"",
        "\"5\"\" [@Price]\"&[@Quantity]              | \"5\"\" [@Price]\"&Sales[[#This Row],[Quantity]]",
        "[@Quantity]*Summary!C1                      | Sales[[#This Row],[Quantity]]*Summary!C1",
    })
    void areWrittenInTheLongFormInsideTheTable(String formula, String expected) {
        assertThat(cell(inTable(formula), "Data", "E4").getCellFormula()).isEqualTo(expected);
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "ROWS(Sales)                                 | ROWS(Sales[])                              | 2",
        "ROWS(sales)+1                               | ROWS(Sales[])+1                            | 3",
        "ROWS(Sales[])                               | ROWS(Sales[])                              | 2",
        "ROWS(Sales[#Data])                          | ROWS(Sales[#Data])                         | 2",
        "ROWS(Sales[ #all ])                         | ROWS(Sales[#All])                          | 4",
        "ROWS(Sales[[#Headers],[#Data]])             | ROWS(Sales[[#Headers],[#Data]])            | 3",
        "ROWS(Sales[[#Data],[#Totals]])              | ROWS(Sales[[#Data],[#Totals]])             | 3",
        "ROWS(Sales[[#Data],[#Headers]])             | ROWS(Sales[[#Headers],[#Data]])            | 3",
        "SUM(Sales[[#Totals],[#Data],[Quantity]])    | SUM(Sales[[#Data],[#Totals],[Quantity]])   | 10",
        "COUNTA(Sales[#Headers])                     | COUNTA(Sales[#Headers])                    | 4",
        "SUM(Sales[[Quantity]:[Unit price]])         | SUM(Sales[[Quantity]:[Unit price]])        | 335",
        "SUM(Sales[[#Data] , [Quantity] : [Unit price]]) | SUM(Sales[[#Data],[Quantity]:[Unit price]]) | 335",
        "SUM(Sales[[#Data],[QUANTITY]])              | SUM(Sales[[#Data],[Quantity]])             | 5",
        "SUM(Sales[Quantity])-SUM(Data!C3:C4)        | SUM(Sales[Quantity])-SUM(Data!C3:C4)       | 0",
        "SUM(Sales[Quantity])+COUNTA('Data'!B2:B9)   | SUM(Sales[Quantity])+COUNTA('Data'!B2:B9)  | 9",
    })
    void referToPartsOfTheTableFromAnywhere(String formula, String expected, double result) {
        Cell cell = cell(outside(formula), "Summary", "B2");

        assertThat(cell.getCellFormula()).isEqualTo(expected);
        assertThat(valueOf(cell)).isEqualTo(result);
    }

    @Test
    void escapeSpecialCharactersOfHeaders() {
        assertThat(cell(outside("COUNT(Sales[Amount '[$']])"), "Summary", "B2").getCellFormula()).isEqualTo("COUNT(Sales[Amount '[$']])");
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '"', value = {
        "'  '|SUM(Sales[[  ]])",
        "' Net '|SUM(Sales[[ Net ]])",
        "'Net'|SUM(Sales[Net])",
        "'@Net'|SUM(Sales['@Net])",
        "'#Data'|SUM(Sales['#Data])",
    })
    void cannotTakeAHeaderForAnythingElse(String quotedHeader, String formula) {
        String header = quotedHeader.substring(1, quotedHeader.length() - 1);
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().generateCells(List.of("Year", header), CellGenerator::havingValue)
            .nextRow().generateCells(List.of(2026, 7), CellGenerator::havingValue)
            .endTable(SALES.withTotals(TableTotals.labeled("Total").with(1, TotalsRowFunction.SUM)));
        sheet.cell("D1").withFormula(formula);

        Workbook workbook = saveAndReopen(sheet.createWorkbook());

        assertThat(cell(workbook, "Data", "D1").getCellFormula()).isEqualTo(formula);
        assertThat(cell(workbook, "Data", "B3").getCellFormula()).isEqualTo(formula.replace("SUM(", "SUBTOTAL(109,"));
    }

    @ParameterizedTest
    @ValueSource(strings = {"=MAX([Amount])", "MAX(Sales[Amount])"})
    void workInTheTotalsRow(String formula) {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().generateCells(List.of("Item", "Amount"), CellGenerator::havingValue)
            .nextRow().generateCells(List.of("Paper", 7), CellGenerator::havingValue)
            .endTable(SALES.withTotals(TableTotals.labeled("Highest").withFormula("Amount", formula)));

        Workbook workbook = saveAndReopen(sheet.createWorkbook());

        assertThat(cell(workbook, "Data", "B3").getCellFormula()).isEqualTo("MAX(Sales[Amount])");
        assertThat(valueOf(cell(workbook, "Data", "B3"))).isEqualTo(7);
        CTTableColumn column = ((XSSFSheet) workbook.getSheetAt(0)).getTables().get(0).getCTTable().getTableColumns().getTableColumnArray(1);
        assertThat(column.getTotalsRowFormula().getStringValue()).isEqualTo("MAX(Sales[Amount])");
    }

    @Test
    void referToATableWhoseNameHasCombiningMarks() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().havingValue("Amount").nextRow().nextCell().havingValue(7).endTable(SALES.withName("\u092C\u093F\u0915\u094D\u0930\u0940"));
        sheet.cell("C1").withFormula("SUM(\u092C\u093F\u0915\u094D\u0930\u0940[Amount])");

        assertThat(cell(saveAndReopen(sheet.createWorkbook()), "Data", "C1").getCellFormula()).isEqualTo("SUM(\u092C\u093F\u0915\u094D\u0930\u0940[Amount])");
    }

    @Test
    void meanTheTableThatTheyAreIn() {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN, "[@Quantity]", null);
        sheet.cell("B8").startTable().havingValue("Weight").nextCell().havingValue("Twice");
        sheet.cell("B9").havingValue(4);
        sheet.cell("C9").withFormula("2*[@Weight]").endTable(TableStyle.TABLE_STYLE_MEDIUM_2);

        Workbook workbook = saveAndReopen(sheet.createWorkbook());

        assertThat(cell(workbook, "Data", "C9").getCellFormula()).isEqualTo("2*Table1[[#This Row],[Weight]]");
        assertThat(valueOf(cell(workbook, "Data", "C9"))).isEqualTo(8);
    }

    @Test
    void referToAColumnWithALinkAsItsHeader() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().havingValue(new Link("https://example.com", "Amount")).nextRow().nextCell().havingValue(7)
            .endTable(SALES.withTotals(TableTotals.NONE.with("Amount", TotalsRowFunction.SUM)));
        sheet.cell("C1").withFormula("SUM(Sales[Amount])");

        assertThat(valueOf(cell(saveAndReopen(sheet.createWorkbook()), "Data", "C1"))).isEqualTo(7);
    }

    @Test
    void canUseTheNameOfATableThatWasNotNamed() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().havingValue("Amount").nextRow().nextCell().havingValue(7).endTable(TableStyle.TABLE_STYLE_MEDIUM_2);
        sheet.cell("C1").withFormula("SUM(Table1[Amount])");

        assertThat(valueOf(cell(saveAndReopen(sheet.createWorkbook()), "Data", "C1"))).isEqualTo(7);
    }

    @ParameterizedTest
    @ValueSource(strings = {"\"Sales\"", "\"Sales[Nothing]\"", "\"a\"\"Sales\"", "Sales!A1", "'Sales'!A1", "'Bob''s Sales'!A1",
        "COUNTA(Sales:Zoo!A1)", "COUNTA(Sales:'Zoo'!A1)", "Sales2!A1"})
    void leaveOtherThingsWithTheSameNameAlone(String formula) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN, null, null);
        for (String name : List.of("Sales", "Sales2", "Zoo", "Bob's Sales")) {
            sheet.workbook().sheet(name).cell("A1").havingValue(1);
        }
        sheet.workbook().sheet("Summary").cell("B2").withFormula(formula);

        assertThat(cell(sheet.createWorkbook(), "Summary", "B2").getCellFormula()).isEqualTo(formula);
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "SUM(Sale[Quantity])       | refers to the table Sale, which the workbook does not have",
        "SUM(Sales[Price])         | refers to the column 'Price' of Sales, which has Product, Quantity, Unit price, Amount [$]",
        "[@Quantity]               | refers to [@Quantity] without a table, but the cell is not in one",
        "Sales[@Quantity]          | refers to its own row of Sales, which has no data there",
        "Sales[#Rows]              | refers to #Rows, which is not a part of a table. Write '# for a header with a #",
        "Sales[[#All],[#Data]]     | cannot combine #All and #Data",
        "Sales[[#Totals],[#Headers]] | cannot combine #Totals and #Headers",
        "Sales[[#Data],[#Data]]    | cannot combine #Data and #Data",
        "Sales[Quantity            | has a bracket that is not closed",
        "Sales[[Quantity],[Unit price]] | has a reference that cannot be read: [[Quantity],[Unit price]]",
        "Sales[[Product]:[Quantity]:[Unit price]] | has a reference that cannot be read: [[Product]:[Quantity]:[Unit price]]",
        "Sales[[Quantity]:]        | has a reference that cannot be read: [[Quantity]:]",
        "Sales[[#All]:[Quantity]]  | has a reference that cannot be read: [[#All]:[Quantity]]",
        "Sales[[Quantity]:[#All]]  | has a reference that cannot be read: [[Quantity]:[#All]]",
        "Sales[Quantity]5          | has something right next to the reference Sales[Quantity]",
        "$Sales                    | has something right next to the reference Sales",
        "SUM(Sales[Quantity]       | cannot be read",
        "Sales[Quantity]+Nothing   | cannot be read",
    })
    void nameWhatIsWrong(String formula, String problem) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN, null, formula);

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
            .withMessage("The formula '%s' in cell B2 on sheet 'Summary' %s", formula, problem);
    }

    @ParameterizedTest
    @ValueSource(strings = {"B2", "B5"})
    void cannotReferToARowWithoutData(String nameOfCell) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN, null, null);
        sheet.cell(nameOfCell).withFormula("[@Quantity]");

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("refers to its own row of Sales, which has no data there");
    }

    @Test
    void cannotReferToATotalsRowThatIsNotThere() {
        SheetGenerator sheet = WorkbookGenerator.createSheet("Data");
        sheet.startTable().havingValue("Amount").nextRow().nextCell().havingValue(7).endTable(SALES);
        sheet.cell("C1").withFormula("Sales[#Totals]");

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessageContaining("refers to the totals row of Sales, which has none");
    }

    @Test
    void cannotReferToOtherWorkbooksAsBefore() {
        for (String formula : List.of("[Book.xlsx]Sheet1!A1", "[Book.xlsx]!Rate", "Book.xlsx!Sales[Quantity]", "'[Sales]Sheet1'!A1", "[Book.xlsx")) {
            SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN, null, formula);

            assertThatIllegalArgumentException().as(formula).isThrownBy(sheet::createWorkbook)
                .withMessageStartingWith("The formula '" + formula + "' in cell B2 on sheet 'Summary' cannot be read: ");
        }
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_OPEN", mode = EnumSource.Mode.EXCLUDE)
    void areRefusedWhereTablesAreNotWritten(WorkbookType type) {
        for (String formula : List.of("SUM(Sales[Quantity])", "ROWS(Sales)", "[@Quantity]", "SUM(Unknown[Quantity])")) {
            SheetGenerator sheet = sales(type, null, formula);

            assertThatIllegalArgumentException().as(formula).isThrownBy(sheet::createWorkbook)
                .withMessage("The formula '%s' in cell B2 on sheet 'Summary' refers to a table, but %s writes no tables. "
                    + "Refer to cells such as A2:A9, or use EXCEL_OPEN", formula, type);
        }
    }

    @Test
    void isTheRuleOfTheColumnForNewRows() {
        assertThat(ruleOfColumn("[@Quantity]*[@[Unit price]]*Summary!$C$1", null))
            .isEqualTo("Sales[[#This Row],[Quantity]]*Sales[[#This Row],[Unit price]]*Summary!$C$1");
    }

    @ParameterizedTest
    @ValueSource(strings = {"[@Quantity]*G3", "[@Quantity]*$G3", "[@Quantity]*SUM(3:4)", "[@Quantity]*SUM($3:4)", "3*4"})
    void isNoRuleIfTheNextRowWouldNeedAnotherOne(String formula) {
        assertThat(ruleOfColumn(formula, null)).isNull();
    }

    @Test
    void isNoRuleIfOneRowIsDifferent() {
        assertThat(ruleOfColumn("[@Quantity]", "[@Quantity]+1")).isNull();
    }

    private static String ruleOfColumn(String formula, String inLastRow) {
        SheetGenerator sheet = sales(WorkbookType.EXCEL_OPEN, formula, null);
        if (inLastRow != null) {
            sheet.cell("E4").withFormula(inLastRow);
        }
        XSSFSheet written = (XSSFSheet) saveAndReopen(sheet.createWorkbook()).getSheet("Data");
        CTTableColumn column = written.getTables().get(0).getCTTable().getTableColumns().getTableColumnArray(3);
        return column.isSetCalculatedColumnFormula() ? column.getCalculatedColumnFormula().getStringValue() : null;
    }

    /** A streamed workbook does not read its formulas. */
    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_STREAM", mode = EnumSource.Mode.EXCLUDE)
    void saysWhereAFormulaWithAnUnknownNameIs(WorkbookType type) {
        CellGenerator cell = WorkbookGenerator.createNewWorkbook(type).sheet("Orders").cell("B2").withFormula("SUM(Order)");

        assertThatThrownBy(cell::createWorkbook).isInstanceOf(IllegalArgumentException.class)
            .hasMessageStartingWith("The formula 'SUM(Order)' in cell B2 on sheet 'Orders' cannot be read: ").hasMessageContaining("'Order'");
    }

    /** Excel does not open a file with a longer formula, not counting the equals sign. */
    @Test
    void canHaveAsManyCharactersAsExcelReads() {
        // Not thousands of small parts, for which POI needs a deep stack.
        String formula = "=" + ("\"" + "x".repeat(253) + "\"&").repeat(31) + "\"" + "x".repeat(254) + "\"";

        Workbook workbook = WorkbookGenerator.createSheet("Orders").cell("B2").withFormula(formula).createWorkbook();

        assertThat(cell(workbook, "Orders", "B2").getCellFormula()).hasSize(8192);
    }

    @ParameterizedTest
    @EnumSource(value = WorkbookType.class, names = "EXCEL_BIN", mode = EnumSource.Mode.EXCLUDE)
    void cannotBeLongerThanExcelReads(WorkbookType type) {
        CellGenerator cell = WorkbookGenerator.createNewWorkbook(type).sheet("Orders").cell("B2").withFormula("1" + "+1".repeat(4096));

        assertThatThrownBy(cell::createWorkbook).isInstanceOf(IllegalArgumentException.class)
            .hasMessage("The formula '1" + "+1".repeat(98) + "...' in cell B2 on sheet 'Orders' has 8193 characters, but Excel can read only 8192");
    }

    /** References to a sheet with a long name take few bytes. */
    @Test
    void canHaveMoreCharactersInTheBinaryFormat() {
        String sheet = "x".repeat(31);
        String formula = sheet + "!$A$2" + ("+" + sheet + "!$A$2").repeat(249);

        Workbook workbook = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_BIN).sheet(sheet).cell("B2").withFormula(formula).createWorkbook();

        assertThat(cell(workbook, sheet, "B2").getCellFormula()).isEqualTo(formula).hasSizeGreaterThan(9000);
    }

    /** A2 takes 5 bytes, and a plus sign takes 1. */
    @ParameterizedTest
    @ValueSource(ints = {8202, 8203})
    void cannotBeLargerThanExcelReadsInTheBinaryFormat(int size) {
        String formula = "+".repeat(size - 8201) + "A2" + "+A2".repeat(1366);
        CellGenerator cell = WorkbookGenerator.createNewWorkbook(WorkbookType.EXCEL_BIN).sheet("Orders").cell("B2").withFormula(formula);

        if (size == 8202) {
            assertThat(cell(cell.createWorkbook(), "Orders", "B2").getCellFormula()).isEqualTo(formula);
        } else {
            assertThatThrownBy(cell::createWorkbook).isInstanceOf(IllegalArgumentException.class)
                .hasMessage("The formula '++A2" + "+A2".repeat(64) + "+...' in cell B2 on sheet 'Orders' needs 8203 bytes in this file format, but Excel can read only 8202");
        }
    }

    @Test
    void areAsLongAsTheirLongForm() {
        String formula = "[@Quantity]" + "+[@Quantity]".repeat(271) + "+1".repeat(16);

        assertThat(cell(inTable(formula + " "), "Data", "E3").getCellFormula()).hasSize(8192);
        assertThatThrownBy(() -> inTable(formula + "  ")).isInstanceOf(IllegalArgumentException.class)
            .hasMessageStartingWith("The formula '[@Quantity]+[@Quantity]")
            .hasMessageEndingWith("...' in cell E3 on sheet 'Data' has 8193 characters with its references to tables in the long form of the file, "
                + "but Excel can read only 8192");
    }

    @Test
    void saysWhereAFormulaWithATextThatIsTooLongIs() {
        CellGenerator cell = WorkbookGenerator.createNewWorkbook().sheet("Orders").cell("B2").withFormula("LEN(\"" + "x".repeat(256) + "\")");

        assertThatThrownBy(cell::createWorkbook).isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("in cell B2 on sheet 'Orders' cannot be read: ");
    }
}
