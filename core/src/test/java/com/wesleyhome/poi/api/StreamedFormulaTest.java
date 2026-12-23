package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.util.DefaultTempFileCreationStrategy;
import org.apache.poi.util.TempFile;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;

import java.nio.file.Path;
import java.util.List;
import java.util.stream.Stream;

import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;
import static org.assertj.core.api.Assertions.catchThrowable;

/** Which formulas a streamed workbook refuses. Excel was asked whether it opens a file with each of these. */
class StreamedFormulaTest {

    private static final DefaultTableConfiguration ITEMS = new DefaultTableConfiguration(null).withName("Items");

    /** The table Items in A1:A2, and the formula in C1. */
    private static SheetGenerator sheetWith(WorkbookType type, String formula) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(type, "Data");
        sheet.startTable().havingValue("a").nextRow().nextCell().havingValue(3).endTable(ITEMS);
        sheet.cell("C1").withFormula(formula);
        return sheet;
    }

    private static String written(String formula) {
        Sheet sheet = saveAndReopen(sheetWith(WorkbookType.EXCEL_STREAM, formula).createWorkbook()).getSheet("Data");
        return sheet.getRow(0).getCell(2).getCellFormula();
    }

    static Stream<String> readableOnlyForExcel() {
        return Stream.of(
            "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)",
            "_xlfn.LET(_xlpm.x,SUM(Items[a]),_xlpm.x+1)",
            "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+SUM(Items[a]))(2)",
            "SUM(_xlfn.MAP(Items[a],_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)))",
            "_xlfn.LAMBDA(1)()",
            "_xlfn.REDUCE(0,Items[a],_xleta.SUM)",
            "SUM(@A1:A3)",
            // More than 255 characters.
            "HYPERLINK(\"https://example.com/" + "x".repeat(260) + "\",\"a\")",
            "\"" + "x\"\"".repeat(100) + "\"&\"y\"",
            // Excel shows #NAME? or #REF! until it finds these.
            "Rate*2",
            "SUM(Rate,Rate.2)",
            "A1:Rate",
            "MyFunction(1)",
            "RC1048577",
            // Names that look like columns, numbers or addresses.
            "Net.Pay*2",
            "SUM(Jan.Tot,1)",
            "Net.Pay.Sum",
            "FY.2026",
            "A.B",
            "Data!Net.Pay",
            "R2.Net",
            "C1.Sales",
            "C0X",
            "RCX",
            "R1048577C1",
            // Functions of this or another workbook.
            "My.Fn(1)",
            "Data!MyFn(1)",
            "PERSONAL.XLSB!MyFn(1)",
            "'C:\\dir\\Book.xlam'!MyFn(1)",
            "Book.xlsx!MyFn(1)",
            "'[Book.xlsx]Sheet1'!MyFn(1)",
            "'It''s (1)'!A1",
            "DDE|topic!item",
            "SUM(Data:Other!#REF!,1)",
            "1e10",
            "1.5e3",
            "1.000000e+10",
            "'[Book.xlsx]Sheet1'!A1",
            "SUM('[Book.xlsx]Sheet1'!A1:A3)",
            "'[Book.xlsx]Sheet1'!Rate");
    }

    @ParameterizedTest
    @MethodSource("readableOnlyForExcel")
    void isWrittenIfOnlyExcelCanReadIt(String formula) {
        assertThat(written(formula)).isEqualTo(formula);
    }

    @ParameterizedTest
    @ValueSource(strings = {"_xlfn.XLOOKUP(3,Items[a],Items[a])", "SUM(_xlfn.ANCHORARRAY(A1))", "SUM(_xlfn._xlws.FILTER(Items[a],Items[a]>3))", "_xlfn.SINGLE(A1:A3)"})
    void canHaveOtherNewFunctions(String formula) {
        assertThat(written(formula)).isEqualTo(formula);
    }

    /** The signs of what POI cannot read do not count in a text or the name of a sheet. */
    static Stream<String> unreadable() {
        return Stream.of("SUM(1,2", "1+*2", "SUM(Items[a]", "A1#", "SUM(1;2)", "{1;2,3}", "ABS(1,2)", "\"a", "R", "C", "RC", "r1c1", "R12C34",
            "R1X", "R2D2", "RC4X", "C1_x", "R1C1_x", "R01C1", "C007X", "R1C1.x", "Book.xlsx!RC",
            "'x@y'!A1+SUM(1", "'_xlpm.'!A1+SUM(1", "PERSONAL.XLSB!MyFn(1", "Net.Pay*", "Net.Pay 2+", "1e10+", "A1||B1", "A1\u00A0+1", "(1)(2)", "#REF!A1",
            "_xlfn.LET(_xlpm.x,1,_xlpm.x+1", "_xlfn.LAMBDA(", "@", "@A1:A3+",
            "\"@\"&SUM(1", "\"_xlpm.\"&SUM(1", "\"\"\"@\"&SUM(1", "\"_xlfn.LAMBDA(\"&\"_xleta.\"&SUM(1", "\"" + "x".repeat(300) + "\"&SUM(1", "my_xlpm.x+SUM(1",
            "\"" + "x\"\"".repeat(100) + "&SUM(1");
    }

    @ParameterizedTest
    @MethodSource("unreadable")
    void isRefusedIfExcelCannotReadItEither(String formula, @TempDir Path directory) {
        Throwable streamed = TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()),
            () -> catchThrowable(sheetWith(WorkbookType.EXCEL_STREAM, formula)::createWorkbook));

        assertThat(streamed).isInstanceOf(IllegalArgumentException.class).hasMessageStartingWith("The formula '" + formula + "' in cell C1 on sheet 'Data' cannot be read");
        assertThat(catchThrowable(sheetWith(WorkbookType.EXCEL_OPEN, formula)::createWorkbook)).isInstanceOf(IllegalArgumentException.class);
        assertThat(directory).isEmptyDirectory();
    }

    @Test
    void canUseANameThatIsAddedToTheCreatedWorkbook() {
        Workbook workbook = sheetWith(WorkbookType.EXCEL_STREAM, "Rate*SUM(Items[a])").createWorkbook();
        Name name = workbook.createName();
        name.setNameName("Rate");
        name.setRefersToFormula("Data!$A$2");

        Cell cell = saveAndReopen(workbook).getSheet("Data").getRow(0).getCell(2);

        assertThat(cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator().evaluate(cell).getNumberValue()).isEqualTo(9);
    }

    @Test
    void stillNeedsItsTables() {
        assertThatIllegalArgumentException().isThrownBy(sheetWith(WorkbookType.EXCEL_STREAM, "_xlfn.LET(_xlpm.x,SUM(Other[a]),_xlpm.x)")::createWorkbook)
            .withMessageContaining("refers to the table Other, which the workbook does not have");
    }

    @ParameterizedTest
    @ValueSource(strings = {"SUM(1,2", "SUM(Items[a]"})
    void isRefusedInAStreamedRow(String formula, @TempDir Path directory) {
        SheetGenerator sheet = sheetWith(WorkbookType.EXCEL_STREAM, "1+1");
        sheet.streamRows(List.of("1+1", "SUM(Items[a])", formula), (row, item) -> row.nextCell().withFormula(item));

        TempFile.withStrategy(new DefaultTempFileCreationStrategy(directory.toFile()), () -> {
            assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook)
                .withMessageStartingWith("The formula '" + formula + "' in cell A5 on sheet 'Data' cannot be read");
            return null;
        });

        assertThat(directory).isEmptyDirectory();
    }
}
